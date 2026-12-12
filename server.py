import csv
import json
import os
import re
import subprocess
import sys
from pathlib import Path
from flask import Flask, jsonify, request, send_from_directory
import openpyxl

BASE_DIR = Path(__file__).resolve().parent
DESKTOP_DIR = Path(os.path.expanduser("~")) / "Desktop"
IS_RENDER = os.environ.get("RENDER", "").strip().lower() == "true"


def resolve_report_dir(env_var: str, desktop_subdir: str, local_subdir: str) -> Path:
    custom = os.environ.get(env_var, "").strip()
    if custom:
        folder = Path(custom)
    elif IS_RENDER:
        folder = Path("/tmp") / local_subdir
    else:
        desktop_path = DESKTOP_DIR / desktop_subdir
        folder = desktop_path if desktop_path.exists() else (BASE_DIR / local_subdir)
    folder.mkdir(parents=True, exist_ok=True)
    return folder


REPORTS_DIR = resolve_report_dir("ARVENTO_REPORTS_DIR", "Arvento_Reports", "Arvento_Reports")
ZTRACK_REPORTS_DIR = resolve_report_dir("ZTRACK_REPORTS_DIR", "ZTrack_Reports", "ZTrack_Reports")

ARVENTO_SCRIPT = BASE_DIR / "arvento_download.py"
ZTRACK_SCRIPT = BASE_DIR / "ztrack_download.py"

PREFERRED_PYTHON = Path(os.path.expanduser("~")) / "AppData" / "Local" / "Programs" / "Python" / "Python314" / "python.exe"
PYTHON_EXE = str(PREFERRED_PYTHON) if PREFERRED_PYTHON.exists() else sys.executable
ENABLE_LOCAL_SCRAPERS = os.environ.get("ENABLE_LOCAL_SCRAPERS", "true").lower() in ("1", "true", "yes")

app = Flask(__name__, static_folder=str(BASE_DIR))


def find_html_filename():
    for candidate in ("index.html", "index .html"):
        if (BASE_DIR / candidate).exists():
            return candidate
    for f in BASE_DIR.glob("*.html"):
        return f.name
    return "index.html"


def list_report_files(directory: Path):
    if not directory.exists():
        return []
    files = [
        p for p in directory.iterdir()
        if p.is_file()
        and p.suffix.lower() in (".xlsx", ".xls", ".csv")
        and not p.name.startswith("~$")
    ]
    files.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return files


def get_latest_file_in_dir(directory: Path):
    files = list_report_files(directory)
    return files[0] if files else None


def get_latest_ztrack_pair(directory: Path):
    files = list_report_files(directory)
    vehicle_file = None
    trip_file = None

    for p in files:
        low = p.name.lower()
        if trip_file is None and ("tripsummary" in low or "trip_summary" in low or "trip" in low):
            trip_file = p
        elif vehicle_file is None and ("vehicle" in low or "ztrack" in low):
            vehicle_file = p

    for p in files:
        if vehicle_file is None and p != trip_file:
            vehicle_file = p
        elif trip_file is None and p != vehicle_file:
            trip_file = p

    return vehicle_file, trip_file


def detect_header_row(rows_iter):
    header_idx = 0
    best_score = -1
    keywords = (
        "plate", "license", "vehicle", "device", "object",
        "address", "location", "place", "city",
        "lat", "lon", "lng", "distance", "trip", "state", "status", "date", "time", "km"
    )
    for idx, r in enumerate(rows_iter[:20]):
        score = sum(
            1 for v in r
            if v is not None and any(k in str(v).lower() for k in keywords)
        )
        if score > best_score:
            best_score = score
            header_idx = idx
    return header_idx


def rows_to_records(rows_iter, source_label="", file_name=""):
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
        rec = {"_source": source_label, "_file": file_name}
        for i, h in enumerate(headers):
            val = r[i] if i < len(r) else ""
            rec[h] = "" if val is None else val
        records.append(rec)
    return records


def read_report_rows(file_path: Path, source_label=""):
    suffix = file_path.suffix.lower()
    if suffix == ".csv":
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
            try:
                with open(file_path, "r", encoding=enc, newline="") as f:
                    return rows_to_records(list(csv.reader(f)), source_label, file_path.name)
            except UnicodeDecodeError:
                continue
        with open(file_path, "r", encoding="utf-8", errors="replace", newline="") as f:
            return rows_to_records(list(csv.reader(f)), source_label, file_path.name)

    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.active
    rows_iter = list(ws.iter_rows(values_only=True))
    return rows_to_records(rows_iter, source_label, file_path.name)


def normalize_plate(p):
    s = str(p or "").upper().strip()
    s = re.sub(r"\bET\b", "", s)
    s = re.sub(r"^(?:3|1|2|4|5)[-\s]+", "", s)
    return re.sub(r"[^A-Z0-9]", "", s)


def find_plate_key(row: dict):
    if not isinstance(row, dict):
        return ""
    plate_keys = ("vehicle", "plate", "license", "device", "object", "asset", "name")
    for pk in plate_keys:
        for k, v in row.items():
            if str(k).startswith("_"):
                continue
            kl = str(k).lower().strip()
            if any(skip in kl for skip in ("speed", "time", "date", "location", "distance")):
                continue
            if pk in kl:
                val = str(v or "").strip()
                if val and val.upper() not in ("NA", "N/A"):
                    norm = normalize_plate(val)
                    if len(norm) >= 4:
                        return norm
    for k, v in row.items():
        if str(k).startswith("_"):
            continue
        val = str(v or "").strip()
        if re.search(r"\d{4,}", val):
            norm = normalize_plate(val)
            if len(norm) >= 4:
                return norm
    return ""


def parse_distance_num(row: dict):
    if not isinstance(row, dict):
        return None
    priority_keys = ("distance_km", "distance (km)", "distance", "total distance", "trip distance", "km", "mileage", "odometer")
    for pk in priority_keys:
        for k, v in row.items():
            if str(k).startswith("_"):
                continue
            kl = str(k).lower().strip()
            if "speed" in kl:
                continue
            if kl == pk or "distance" in kl or kl == "km" or kl.endswith("(km)"):
                if v is None or str(v).strip() == "":
                    continue
                cleaned = re.sub(r"[^0-9.-]", "", str(v).replace(",", "")).strip()
                if not cleaned:
                    continue
                try:
                    num = float(cleaned)
                    return 0.0 if num == 0 else round(num, 2)
                except ValueError:
                    continue
    return None


def merge_vehicle_and_trip_summary(vehicle_rows, trip_rows):
    trip_km_by_plate = {}
    for tr in trip_rows or []:
        p_key = find_plate_key(tr)
        if not p_key:
            continue
        km_val = parse_distance_num(tr)
        if km_val is not None:
            trip_km_by_plate[p_key] = round(trip_km_by_plate.get(p_key, 0.0) + km_val, 2)

    merged = []
    seen_plates = set()

    for vr in vehicle_rows or []:
        item = dict(vr)
        p_key = find_plate_key(item)
        if p_key:
            seen_plates.add(p_key)
            if p_key in trip_km_by_plate:
                item["Distance (KM)"] = trip_km_by_plate[p_key]
        merged.append(item)

    for tr in trip_rows or []:
        p_key = find_plate_key(tr)
        if not p_key or p_key in seen_plates:
            continue
        item = dict(tr)
        if p_key in trip_km_by_plate:
            item["Distance (KM)"] = trip_km_by_plate[p_key]
        merged.append(item)
        seen_plates.add(p_key)

    return merged


def extract_json_payload(stdout_text: str):
    if not stdout_text:
        return None
    for line in reversed(stdout_text.strip().splitlines()):
        s = line.strip()
        if s.startswith("{") and s.endswith("}"):
            try:
                parsed = json.loads(s)
                if isinstance(parsed, dict) and isinstance(parsed.get("rows"), list):
                    return parsed
            except json.JSONDecodeError:
                pass
    start = stdout_text.rfind('{"ok"')
    if start != -1:
        try:
            parsed = json.loads(stdout_text[start:])
            if isinstance(parsed, dict) and isinstance(parsed.get("rows"), list):
                return parsed
        except json.JSONDecodeError:
            pass
    return None


def run_ztrack_sync():
    ZTRACK_REPORTS_DIR.mkdir(parents=True, exist_ok=True)
    warning = None
    parsed_stdout = None

    if ENABLE_LOCAL_SCRAPERS and ZTRACK_SCRIPT.exists():
        try:
            proc = subprocess.run(
                [PYTHON_EXE, str(ZTRACK_SCRIPT)],
                cwd=str(BASE_DIR),
                capture_output=True,
                text=True,
                timeout=75,
            )
            parsed_stdout = extract_json_payload(proc.stdout)
            if proc.returncode != 0:
                err_detail = (proc.stderr or proc.stdout or "").strip()
                warning = f"ztrack exit({proc.returncode}): {err_detail[-250:]}"
        except subprocess.TimeoutExpired:
            warning = "ztrack timed out (75s)"
        except Exception as exc:
            warning = f"ztrack error: {exc}"

    vehicle_file, trip_file = get_latest_ztrack_pair(ZTRACK_REPORTS_DIR)
    vehicle_rows = read_report_rows(vehicle_file, "ztrack_vehicle") if vehicle_file else []
    trip_rows = read_report_rows(trip_file, "ztrack_trip") if trip_file else []

    if vehicle_rows or trip_rows:
        merged_rows = merge_vehicle_and_trip_summary(vehicle_rows, trip_rows)
        names = [p.name for p in (vehicle_file, trip_file) if p]
        return {
            "source": "ztrack",
            "file": " + ".join(names),
            "rows": merged_rows,
            "warning": warning,
        }

    if parsed_stdout:
        rows = []
        for r in parsed_stdout["rows"]:
            if isinstance(r, dict):
                item = dict(r)
                item.setdefault("_source", "ztrack")
                rows.append(item)
        return {
            "source": "ztrack",
            "file": parsed_stdout.get("file", ""),
            "rows": rows,
            "warning": warning,
        }

    return {
        "source": "ztrack",
        "file": None,
        "rows": [],
        "warning": warning or f"No ZTrack files in {ZTRACK_REPORTS_DIR}",
    }


def run_arvento_sync():
    REPORTS_DIR.mkdir(parents=True, exist_ok=True)
    warning = None
    parsed_stdout = None

    if ENABLE_LOCAL_SCRAPERS and ARVENTO_SCRIPT.exists():
        try:
            proc = subprocess.run(
                [PYTHON_EXE, str(ARVENTO_SCRIPT)],
                cwd=str(BASE_DIR),
                capture_output=True,
                text=True,
                timeout=75,
            )
            parsed_stdout = extract_json_payload(proc.stdout)
            if proc.returncode != 0:
                err_detail = (proc.stderr or proc.stdout or "").strip()
                warning = f"arvento exit({proc.returncode}): {err_detail[-250:]}"
        except subprocess.TimeoutExpired:
            warning = "arvento timed out (75s)"
        except Exception as exc:
            warning = f"arvento error: {exc}"

    latest_file = get_latest_file_in_dir(REPORTS_DIR)
    if latest_file:
        return {
            "source": "arvento",
            "file": latest_file.name,
            "rows": read_report_rows(latest_file, "arvento"),
            "warning": warning,
        }

    if parsed_stdout:
        rows = []
        for r in parsed_stdout["rows"]:
            if isinstance(r, dict):
                item = dict(r)
                item.setdefault("_source", "arvento")
                rows.append(item)
        return {
            "source": "arvento",
            "file": parsed_stdout.get("file", ""),
            "rows": rows,
            "warning": warning,
        }

    return {
        "source": "arvento",
        "file": None,
        "rows": [],
        "warning": warning or f"No file in {REPORTS_DIR}",
    }


@app.route("/")
def serve_index():
    html_name = find_html_filename()
    return send_from_directory(str(BASE_DIR), html_name)


@app.route("/api/upload", methods=["POST"])
def api_upload():
    source = (request.form.get("source") or "").strip().lower()
    uploaded = request.files.get("file")
    if not uploaded or not uploaded.filename:
        return jsonify({"ok": False, "error": "No file uploaded"}), 400

    suffix = Path(uploaded.filename).suffix.lower()
    if suffix not in (".xlsx", ".xls", ".csv"):
        return jsonify({"ok": False, "error": "Unsupported file type"}), 400

    target_dir = ZTRACK_REPORTS_DIR if source == "ztrack" else REPORTS_DIR
    target_dir.mkdir(parents=True, exist_ok=True)
    safe_name = Path(uploaded.filename).name
    dest = target_dir / safe_name
    uploaded.save(dest)
    return jsonify({"ok": True, "saved": str(dest), "source": "ztrack" if source == "ztrack" else "arvento"})


@app.route("/api/sync", methods=["POST", "GET"])
def api_sync():
    req_source = (request.args.get("source") or request.form.get("source") or "").strip().lower()
    try:
        if req_source == "arvento":
            arvento_res = run_arvento_sync()
            ztrack_res = {"source": "ztrack", "file": None, "rows": [], "warning": None}
        elif req_source == "ztrack":
            arvento_res = {"source": "arvento", "file": None, "rows": [], "warning": None}
            ztrack_res = run_ztrack_sync()
        else:
            arvento_res = {"source": "arvento", "file": None, "rows": [], "warning": None}
            ztrack_res = run_ztrack_sync()

        combined_rows = list(arvento_res["rows"]) + list(ztrack_res["rows"])
        warnings = [w for w in (arvento_res["warning"], ztrack_res["warning"]) if w]
        files_used = [f for f in (arvento_res["file"], ztrack_res["file"]) if f]

        payload = {
            "ok": True,
            "file": " + ".join(files_used) if files_used else "",
            "count": len(combined_rows),
            "counts": {
                "arvento": len(arvento_res["rows"]),
                "ztrack": len(ztrack_res["rows"]),
            },
            "rows": combined_rows,
        }
        if warnings:
            payload["warning"] = " | ".join(warnings)
        return jsonify(payload)
    except Exception as exc:
        return jsonify({
            "ok": True,
            "file": "",
            "count": 0,
            "counts": {"arvento": 0, "ztrack": 0},
            "rows": [],
            "warning": str(exc),
        })


if __name__ == "__main__":
    REPORTS_DIR.mkdir(parents=True, exist_ok=True)
    ZTRACK_REPORTS_DIR.mkdir(parents=True, exist_ok=True)
    port = int(os.environ.get("PORT", "5000"))
    app.run(host="0.0.0.0", port=port, debug=False)
