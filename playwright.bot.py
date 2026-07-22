from pathlib import Path
from datetime import datetime

from playwright.sync_api import sync_playwright
from openpyxl import Workbook
from openpyxl.drawing.image import Image

# -----------------------------
# Configuration
# -----------------------------
URL = "https://woolvy.com"

OUTPUT_DIR = Path("output")
OUTPUT_DIR.mkdir(exist_ok=True)

timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

SCREENSHOT = OUTPUT_DIR / f"woolvy_{timestamp}.png"
EXCEL = OUTPUT_DIR / f"Woolvy_Report_{timestamp}.xlsx"


def main():

    with sync_playwright() as p:

        # Launch Google Chrome
        browser = p.chromium.launch(
            channel="chrome",
            headless=False
        )

        page = browser.new_page(
            viewport={"width": 1600, "height": 900}
        )

        print("Opening website...")

        page.goto(
            URL,
            wait_until="domcontentloaded",
            timeout=60000
        )

        # Allow page to finish rendering
        page.wait_for_timeout(3000)

        print("Taking screenshot...")

        page.screenshot(
            path=str(SCREENSHOT),
            full_page=True
        )

        browser.close()

    print("Creating Excel workbook...")

    wb = Workbook()
    ws = wb.active
    ws.title = "Woolvy"

    ws["A1"] = "Website"
    ws["B1"] = URL

    ws["A2"] = "Date"
    ws["B2"] = datetime.now().strftime("%d-%m-%Y")

    ws["A3"] = "Time"
    ws["B3"] = datetime.now().strftime("%H:%M:%S")

    ws["A5"] = "Website Screenshot"

    img = Image(str(SCREENSHOT))

    # Resize for Excel
    img.width = 900
    img.height = 500

    ws.add_image(img, "A6")

    ws.column_dimensions["A"].width = 25
    ws.column_dimensions["B"].width = 35

    wb.save(EXCEL)

    print("=" * 60)
    print("Automation Completed Successfully")
    print(f"Screenshot : {SCREENSHOT}")
    print(f"Excel File : {EXCEL}")
    print("=" * 60)


if __name__ == "__main__":
    main()