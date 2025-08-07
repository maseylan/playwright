import asyncio
from playwright.async_api import async_playwright
import random
import time

# === Configuration ===
TARGET_URL = "https://app.vulnersight.tilabs.co/dashboard"
proxy = "193.123.254.68:31916"  # Replace with your proxy
# TARGET_URL = "https://google.com/maps"

latitude = 37.7749
longitude = -122.4194
accuracy = 100

# === Delay to Simulate Human Behavior ===
delay = random.uniform(2, 5)
print(f"[INFO] Sleeping for {delay:.1f}s before starting...")
time.sleep(delay)

async def main():
    async with async_playwright() as p:
        chromium = p.chromium

        launch_args = {
            "headless": False,
            "args": [
                "--disable-blink-features=AutomationControlled",
                "--disable-web-security",
                "--no-sandbox",
                "--disable-dev-shm-usage",
                "--disable-gpu",
                "--disable-infobars",
                "--start-maximized",
                "--window-position=0,0"
            ]
        }

        if proxy:
            launch_args["proxy"] = {"server": proxy}

        browser = await chromium.launch(**launch_args)

        context = await browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/115.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1920, "height": 1080},
            locale="en-US",
            permissions=["geolocation"],
            geolocation={"latitude": latitude, "longitude": longitude},
            color_scheme="light",
            extra_http_headers={
                "Accept-Language": "en-US,en;q=0.9",
                "Sec-CH-UA": '"Google Chrome";v="115", "Chromium";v="115", "Not.A/Brand";v="8"',
                "Sec-CH-UA-Mobile": "?0",
                "Sec-CH-UA-Platform": '"Windows"',
                "Referer": "https://www.theagencyre.com/",
                "Upgrade-Insecure-Requests": "1"
            }
        )

        page = await context.new_page()

        # === Stealth Layer (Browser Fingerprint Evasion) ===
        await page.add_init_script("""
        Object.defineProperty(navigator, 'webdriver', { get: () => false });
        window.navigator.chrome = { runtime: {} };
        Object.defineProperty(navigator, 'plugins', { get: () => [1, 2, 3] });
        Object.defineProperty(navigator, 'languages', { get: () => ['en-US', 'en'] });
        Object.defineProperty(navigator, 'hardwareConcurrency', { get: () => 8 });
        """)

        # === Go to the page ===
        try:
            await page.goto(TARGET_URL, wait_until="networkidle")
            print(f"[INFO] Page loaded: {TARGET_URL}")
        except Exception as e:
            print(f"[ERROR] Failed to load page: {e}")
            await browser.close()
            return

        # === Simulate Human Interaction (Optional but recommended) ===
        await page.mouse.move(random.randint(100, 300), random.randint(100, 300))
        await asyncio.sleep(random.uniform(1.5, 3.5))

        # === Stay on page ===
        while True:
            await asyncio.sleep(160)

asyncio.run(main())
