from playwright.sync_api import sync_playwright
import time

with sync_playwright() as p:
    browser = p.chromium.launch(headless=True)

    # Screenshot 2: Inception selected
    page2 = browser.new_page(viewport={"width": 1280, "height": 820})
    page2.goto("http://localhost:8501", wait_until="networkidle", timeout=20000)
    time.sleep(4)
    # Click the selectbox
    page2.locator('[data-testid="stSelectbox"]').first.click()
    time.sleep(1)
    page2.get_by_role("option", name="Inception").click()
    time.sleep(4)
    page2.screenshot(path="screenshot_2_inception.png", full_page=False)
    print("Screenshot 2 (Inception) saved")

    # Screenshot 3: Dangal selected (Bollywood example)
    page3 = browser.new_page(viewport={"width": 1280, "height": 820})
    page3.goto("http://localhost:8501", wait_until="networkidle", timeout=20000)
    time.sleep(4)
    page3.locator('[data-testid="stSelectbox"]').first.click()
    time.sleep(1)
    page3.get_by_role("option", name="Dangal").click()
    time.sleep(4)
    page3.screenshot(path="screenshot_3_dangal.png", full_page=False)
    print("Screenshot 3 (Dangal) saved")

    browser.close()

print("All screenshots saved.")
