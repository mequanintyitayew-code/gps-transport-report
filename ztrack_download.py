import csv
import json
import os
import re
import sys
from datetime import datetime
from pathlib import Path
import openpyxl
from playwright.sync_api import sync_playwright

BASE_DIR = Path(__file__).resolve().parent
DESKTOP_DIR = Path(os.path.expanduser("~")) / "Desktop"


def resolve_ztrack_dir() -> Path:
    custom = os.environ.get("ZTRACK_REPORTS_DIR", "").strip()
    if custom:
        d = Path(custom)
    elif os.environ.get("RENDER", "").strip().lower() == "true":
        d = Path("/tmp/ZTrack_Reports")
    elif DESKTOP_DIR.exists():
        d = DESKTOP_DIR / "ZTrack_Reports"
    else:
        d = BASE_DIR / "ZTrack_Reports"
    d.mkdir(parents=True, exist_ok=True)
    return d


ZTRACK_REPORTS_DIR = resolve_ztrack_dir()

ZTRACK_URL = "https://gps2.ztrackinsight.com/"
LOGIN_URL = "https://gps2.ztrackinsight.com/login"
TRIP_SUMMARY_URL = "https://gps2.ztrackinsight.com/trip_summary_report"
ZTRACK_USER = os.environ.get("ZTRACK_USER", "handargem")
ZTRACK_PASS = os.environ.get("ZTRACK_PASS", "A3456789")
COMPANY_NAME = os.environ.get("ZTRACK_COMPANY", "HABESHA OIL")
GROUP_NAME = os.environ.get("ZTRACK_GROUP", "Habesha Oil")

# በ Render ላይ ሁልጊዜ headless=True እንዲሆን ማድረግ (አስፈላጊ ከሆነ ZTRACK_HEADLESS=0 ማድረግ ይቻላል)
_headless_env = os.environ.get("ZTRACK_HEADLESS", os.environ.get("HEADLESS", "")).strip().lower()
if _headless_env in ("0", "false", "no"):
    HEADLESS = False
elif _headless_env in ("1", "true", "yes"):
    HEADLESS = True
else:
    HEADLESS = True


def log(msg: str):
    print(f"[ZTrack] {msg}", file=sys.stderr, flush=True)


def detect_header_row(rows_iter):
    header_idx = 0
    best_score = -1
    keywords = (
        "plate", "license", "vehicle", "location", "address",
        "start location", "end location", "lat", "lon", "lng",
        "timestamp", "time", "date", "speed", "status", "state",
        "distance", "km", "trip", "duration"
    )
    for idx, r in enumerate(rows_iter[:15]):
        score = sum(
            1 for v in r
            if v is not None and any(k in str(v).lower() for k in keywords)
        )
        if score > best_score:
            best_score = score
            header_idx = idx
    return header_idx


def rows_to_records(rows_iter):
    if not rows_iter:
        return []
    header_idx = detect_header_row(rows_iter)
    headers = [
        str(h).strip() if h is not None and str(h).strip() else f"col_{i}"
        for i, h in enumerate(rows_iter[header_idx])
    ]
    records = []
    for r in rows_iter[header_idx + 1:]:
        if not r or all(v is None or str(v).strip() == "" for v in r):
            continue
        rec = {}
        for i, h in enumerate(headers):
            val = r[i] if i < len(r) else ""
            rec[h] = "" if val is None else val
        records.append(rec)
    return records


def read_report_rows(file_path: Path):
    suffix = file_path.suffix.lower()
    if suffix == ".csv":
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
            try:
                with open(file_path, "r", encoding=enc, newline="") as f:
                    return rows_to_records(list(csv.reader(f)))
            except UnicodeDecodeError:
                continue
        with open(file_path, "r", encoding="utf-8", errors="replace", newline="") as f:
            return rows_to_records(list(csv.reader(f)))

    try:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        ws = wb.active
        return rows_to_records(list(ws.iter_rows(values_only=True)))
    except Exception:
        text = file_path.read_text(encoding="utf-8", errors="replace")
        if "<table" in text.lower() or "<tr" in text.lower():
            rows = []
            for tr in re.findall(r"<tr[^>]*>(.*?)</tr>", text, flags=re.S | re.I):
                cells = [
                    re.sub(r"\s+", " ", re.sub(r"<[^>]+>", "", td)).strip()
                    for td in re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", tr, flags=re.S | re.I)
                ]
                if any(cells):
                    rows.append(cells)
            return rows_to_records(rows)
        raise


def _norm_key(val) -> str:
    return re.sub(r"[^a-z0-9]", "", str(val or "").lower())


def _extract_plate_from_record(rec: dict) -> str:
    plate_keys = ("plate", "license", "vehicle", "vehicleno", "vehiclenumber", "plateno", "regno")
    for k, v in rec.items():
        nk = _norm_key(k)
        if any(pk in nk for pk in plate_keys) and str(v).strip():
            return str(v).strip()
    return ""


def _extract_distance_km(rec: dict):
    for k, v in rec.items():
        nk = _norm_key(k)
        if "distance" in nk or nk == "km" or nk.endswith("km") or "totaldistance" in nk:
            txt = str(v).replace(",", "").strip()
            m = re.search(r"-?\d+(?:\.\d+)?", txt)
            if m:
                try:
                    return float(m.group(0))
                except ValueError:
                    return txt
    return None


def merge_vehicle_and_trip_summary(vehicle_rows: list, summary_rows: list) -> list:
    km_by_plate = {}
    summary_by_plate = {}

    for srow in summary_rows:
        plate_raw = _extract_plate_from_record(srow)
        p_norm = _norm_key(plate_raw)
        km_val = _extract_distance_km(srow)
        if p_norm:
            if p_norm not in summary_by_plate:
                summary_by_plate[p_norm] = dict(srow)
            if km_val is not None:
                if p_norm in km_by_plate and isinstance(km_by_plate[p_norm], (int, float)) and isinstance(km_val, (int, float)):
                    km_by_plate[p_norm] = round(km_by_plate[p_norm] + km_val, 2)
                else:
                    km_by_plate[p_norm] = km_val

    merged = []
    seen_plates = set()
    for vrow in vehicle_rows:
        item = dict(vrow)
        plate_raw = _extract_plate_from_record(item)
        p_norm = _norm_key(plate_raw)
        if p_norm:
            seen_plates.add(p_norm)
        km_val = km_by_plate.get(p_norm)
        if km_val is not None:
            item["distance_km"] = km_val
            item["Distance (KM)"] = km_val
            item["Distance (km)"] = km_val
        merged.append(item)

    for p_norm, srow in summary_by_plate.items():
        if p_norm not in seen_plates:
            extra = dict(srow)
            if p_norm in km_by_plate:
                extra["distance_km"] = km_by_plate[p_norm]
                extra["Distance (KM)"] = km_by_plate[p_norm]
                extra["Distance (km)"] = km_by_plate[p_norm]
            merged.append(extra)

    return merged


def _select_dropdown_option(page, trigger_locator, option_text: str):
    if not option_text:
        return
    trigger_locator.click()
    page.wait_for_timeout(500)

    search_box = page.get_by_placeholder(re.compile("search", re.I))
    if search_box.count() > 0 and search_box.first.is_visible():
        search_box.first.fill(option_text)
        page.wait_for_timeout(500)

    opt_role = page.get_by_role("option", name=re.compile(re.escape(option_text), re.I))
    for i in range(opt_role.count()):
        item = opt_role.nth(i)
        if item.is_visible():
            item.click()
            return

    candidates = page.locator("li, div, span, p, button").filter(
        has_text=re.compile(f"^\\s*{re.escape(option_text)}\\s*$", re.I)
    )
    for i in range(candidates.count() - 1, -1, -1):
        item = candidates.nth(i)
        try:
            if item.is_visible():
                tag = item.evaluate("el => el.tagName.toLowerCase()")
                if tag != "input":
                    item.click()
                    return
        except Exception:
            continue

    page.keyboard.press("ArrowDown")
    page.wait_for_timeout(200)
    page.keyboard.press("Enter")


def _select_all_vehicles_if_present(page, prefix_name: str):
    veh_trigger = page.get_by_role("button", name=re.compile(r"^select a vehicle$", re.I)).first
    if veh_trigger.count() == 0:
        veh_trigger = page.locator("button, div[role='combobox']").filter(
            has_text=re.compile(r"^\s*select a vehicle\s*$", re.I)
        ).first
    if veh_trigger.count() == 0 or not veh_trigger.is_visible():
        return

    log(f"[{prefix_name}] Checking Vehicle dropdown...")
    veh_trigger.click()
    page.wait_for_timeout(450)

    all_opt = page.get_by_role("option", name=re.compile(r"^(select all|all vehicles|all)$", re.I)).first
    if all_opt.count() > 0 and all_opt.is_visible():
        all_opt.click()
        page.wait_for_timeout(400)
        return

    all_text = page.locator("li, div, span, button").filter(
        has_text=re.compile(r"^\s*(select all|all vehicles|all)\s*$", re.I)
    ).first
    if all_text.count() > 0 and all_text.is_visible():
        all_text.click()
        page.wait_for_timeout(400)
        return

    page.keyboard.press("Escape")
    page.wait_for_timeout(300)


def _apply_filters_generate_and_export(page, prefix_name: str) -> Path:
    gen_btn = page.get_by_role("button", name=re.compile("generate report", re.I)).first

    if not gen_btn.is_visible():
        log(f"[{prefix_name}] Opening Report Filters...")
        filters_btn = page.get_by_role("button", name=re.compile("report filters", re.I)).first
        filters_btn.wait_for(state="visible", timeout=20000)
        filters_btn.click()
        page.wait_for_timeout(600)
    else:
        log(f"[{prefix_name}] Report Filters panel is already open.")

    log(f"[{prefix_name}] Selecting Company: {COMPANY_NAME}")
    company_trigger = page.get_by_role("button", name=re.compile(r"select a company", re.I)).first
    if company_trigger.count() == 0:
        company_trigger = page.locator("button, div[role='combobox']").filter(
            has_text=re.compile(r"^\s*select a company\s*$", re.I)
        ).first
    if company_trigger.count() > 0 and company_trigger.is_visible():
        _select_dropdown_option(page, company_trigger, COMPANY_NAME)
        page.wait_for_timeout(1000)

    log(f"[{prefix_name}] Selecting Vehicle Group: {GROUP_NAME}")
    group_trigger = page.get_by_role("button", name=re.compile(r"select a vehicle group", re.I)).first
    if group_trigger.count() == 0:
        group_trigger = page.locator("button, div[role='combobox']").filter(
            has_text=re.compile(r"^\s*select a vehicle group\s*$", re.I)
        ).first
    group_trigger.wait_for(state="visible", timeout=15000)
    _select_dropdown_option(page, group_trigger, GROUP_NAME)
    page.wait_for_timeout(900)

    _select_all_vehicles_if_present(page, prefix_name)

    log(f"[{prefix_name}] Clicking Generate Report...")
    gen_btn.wait_for(state="visible", timeout=15000)
    gen_btn.click()
    page.wait_for_timeout(3000)
    try:
        page.wait_for_load_state("networkidle", timeout=20000)
    except Exception:
        pass

    log(f"[{prefix_name}] Exporting as Excel...")
    export_trigger = page.locator("button, [role='menu']").filter(
        has_text=re.compile("export", re.I)
    ).first
    export_trigger.wait_for(state="visible", timeout=25000)
    export_trigger.click()
    page.wait_for_timeout(450)

    with page.expect_download(timeout=30000) as download_info:
        page.get_by_role("menuitem", name=re.compile("export as excel|excel", re.I)).first.click()
    download = download_info.value

    suggested = download.suggested_filename or f"{prefix_name}.xlsx"
    ext = Path(suggested).suffix or ".xlsx"
    stamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    out_path = ZTRACK_REPORTS_DIR / f"{prefix_name}_{stamp}{ext}"
    download.save_as(str(out_path))
    log(f"[{prefix_name}] Saved report to: {out_path}")
    return out_path


def download_ztrack_reports():
    ZTRACK_REPORTS_DIR.mkdir(parents=True, exist_ok=True)
    log(f"Starting Playwright browser (headless={HEADLESS}, dir={ZTRACK_REPORTS_DIR})...")
    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=HEADLESS,
            args=[
                "--no-sandbox",
                "--disable-setuid-sandbox",
                "--disable-dev-shm-usage",
                "--disable-gpu",
                "--no-zygote",
                "--single-process",
            ],
        )
        context = browser.new_context(accept_downloads=True)
        page = context.new_page()
        page.set_default_timeout(30000)

        log(f"Opening login page: {LOGIN_URL}")
        page.goto(LOGIN_URL, wait_until="domcontentloaded")
        page.get_by_role("textbox", name=re.compile("username", re.I)).fill(ZTRACK_USER)
        page.get_by_role("textbox", name=re.compile("password", re.I)).fill(ZTRACK_PASS)
        page.get_by_role("button", name=re.compile("sign in", re.I)).click()
        try:
            page.wait_for_load_state("networkidle", timeout=15000)
        except Exception:
            pass

        go_back_btn = page.get_by_role("button", name="tracking.goBack")
        if go_back_btn.count() > 0 and go_back_btn.first.is_visible():
            go_back_btn.first.click()
            page.wait_for_timeout(400)

        first_btn = page.get_by_role("button").first
        if first_btn.count() > 0 and first_btn.is_visible():
            first_btn.click()
            page.wait_for_timeout(400)

        log("Logged in. Navigating to Vehicle List Report...")
        page.get_by_role("button", name=re.compile("report", re.I)).first.click()
        page.get_by_role("link", name=re.compile("vehicle list report", re.I)).click()
        page.wait_for_url(re.compile("vehicle_list_report", re.I), timeout=20000)
        page.wait_for_timeout(1200)
        vehicle_file = _apply_filters_generate_and_export(page, "ZTrack_Vehicle")

        log("Navigating directly to Trip Summary Report...")
        page.goto(TRIP_SUMMARY_URL, wait_until="commit", timeout=20000)
        page.wait_for_url(re.compile("trip_summary_report", re.I), timeout=20000)
        page.wait_for_timeout(2000)
        summary_file = _apply_filters_generate_and_export(page, "ZTrack_TripSummary")

        context.close()
        browser.close()
        return vehicle_file, summary_file


def main():
    vehicle_file, summary_file = download_ztrack_reports()
    vehicle_rows = read_report_rows(vehicle_file)
    summary_rows = read_report_rows(summary_file)
    merged_rows = merge_vehicle_and_trip_summary(vehicle_rows, summary_rows)

    print(json.dumps({
        "ok": True,
        "file": vehicle_file.name,
        "summary_file": summary_file.name,
        "count": len(merged_rows),
        "rows": merged_rows,
    }, ensure_ascii=False))


if __name__ == "__main__":
    main()
