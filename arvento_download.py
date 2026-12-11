import os
from datetime import datetime
from pathlib import Path
from playwright.sync_api import sync_playwright

USERNAME = os.environ.get("ARVENTO_USERNAME", "gebeyatransport4")
PASSWORD = os.environ.get("ARVENTO_PASSWORD", "GpsNew@2026")

BASE_DIR = Path(__file__).resolve().parent
DESKTOP_DIR = Path(os.path.expanduser("~")) / "Desktop"


def resolve_download_folder() -> str:
    custom = os.environ.get("ARVENTO_DOWNLOAD_DIR", "").strip()
    if custom:
        folder = Path(custom)
    elif DESKTOP_DIR.exists():
        folder = DESKTOP_DIR / "Arvento_Reports"
    else:
        folder = BASE_DIR / "Arvento_Reports"
    folder.mkdir(parents=True, exist_ok=True)
    return str(folder)


DOWNLOAD_FOLDER = resolve_download_folder()


def download_arvento_excel():
    headless_mode = os.environ.get("HEADLESS", "false").lower() in ("1", "true", "yes")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=headless_mode)
        context = browser.new_context(accept_downloads=True, permissions=["geolocation"])
        page = context.new_page()

        print("STEP 1: Opening Arvento...")
        page.goto("https://arvento.com/", timeout=60000)

        try:
            page.get_by_text("Tümünü Kabul Et").click(timeout=5000)
        except Exception:
            pass

        print("STEP 2: Logging in...")
        page.get_by_role("link", name="Giriş Yap").click()
        page.get_by_role("textbox", name="Kullanıcı Adı").fill(USERNAME)
        page.get_by_role("textbox", name="Kullanıcı Şifresi").fill(PASSWORD)
        page.get_by_role("button", name="Giriş").click()

        print("STEP 3: Waiting for Map to load...")
        page.wait_for_url("**/web.arvento.com/**", timeout=60000)

        circle_btn = page.locator(".ewNotchContainer.ui-draggable-handle > .ewCircle")
        circle_btn.wait_for(state="visible", timeout=60000)
        page.wait_for_timeout(4000)

        print("STEP 4: Opening Vehicles & Exporting Excel...")
        circle_btn.click()
        page.wait_for_timeout(1500)

        page.get_by_role("button", name="overflow").click()
        page.wait_for_timeout(1000)

        with page.expect_download() as download_info:
            page.get_by_text("Export as Excel").click()

        download = download_info.value
        timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M")
        file_path = os.path.join(DOWNLOAD_FOLDER, f"Arvento_{timestamp}.xlsx")
        download.save_as(file_path)

        print(f"SUCCESS! File saved to: {file_path}")
        page.wait_for_timeout(2000)
        browser.close()


if __name__ == "__main__":
    download_arvento_excel()