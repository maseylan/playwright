import asyncio
import time

from dotenv import load_dotenv
from playwright.async_api import TimeoutError as PlaywrightTimeoutError
from playwright.async_api import async_playwright
import random
import os
import string
# === CONFIG ===
load_dotenv()

TARGET_URL = os.getenv("url_ticketing")
PROXY_FILE = "proxies.txt"
MAX_RETRIES = 5

# === Hardcoded User-Agent List ===
USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/115.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 13_3_1) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/16.4 Safari/605.1.15",
    "Mozilla/5.0 (Windows NT 10.0; rv:109.0) Gecko/20100101 Firefox/115.0",
    "Mozilla/5.0 (Linux; Android 13; Pixel 6 Pro) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/115.0.0.0 Mobile Safari/537.36",
]

def get_random_user_agent():
    return random.choice(USER_AGENTS)

# === Load Proxies ===
def load_proxies():
    if not os.path.exists(PROXY_FILE):
        print(f"[WARNING] {PROXY_FILE} not found. Using real IP.")
        return []

    with open(PROXY_FILE, "r") as file:
        raw_proxies = [line.strip() for line in file if line.strip()]
        proxies = [f"http://{p}" for p in raw_proxies if ':' in p]

    if not proxies:
        print("[WARNING] No valid proxies found. Using real IP.")
    return proxies

# === Build Stealth Context ===
async def launch_browser_with_proxy(playwright, proxy_url):
    ua = get_random_user_agent()

    browser = await playwright.chromium.launch(headless=False)

    context = await browser.new_context(
        user_agent=ua,
        viewport= None,
        locale="en-US",
        proxy={"server": proxy_url} if proxy_url else None,
    )

    await context.add_init_script(
        """() => {
            Object.defineProperty(navigator, 'webdriver', {get: () => undefined});
            window.chrome = { runtime: {} };
            Object.defineProperty(navigator, 'languages', {get: () => ['en-US', 'en']});
            Object.defineProperty(navigator, 'plugins', {get: () => [1, 2, 3, 4, 5]});
        }"""
    )

    return browser, context

# === Main Logic ===
async def run():
    proxies = load_proxies()
    random.shuffle(proxies)

    async with async_playwright() as playwright:
        for attempt in range(MAX_RETRIES):
            proxy = random.choice(proxies) if proxies else None
            print(f"[Attempt {attempt + 1}] Using proxy: {proxy or 'REAL IP'}")

            try:
                browser, context = await launch_browser_with_proxy(playwright, proxy)
                page = await context.new_page()

                await page.goto(TARGET_URL, timeout=30000)
                # time.sleep(20000)
                print(f"✅ Successfully loaded: {page.url}")

                await page.screenshot(path=f"screenshot_{attempt + 1}.png")
                #Login Page
                await page.fill('input[name="email"]', 'maseylan.s.t.o.r.e@gmail.com')
                await page.fill('input[name="password"]','12345678')
                await page.click('button[type="submit"]')

                try:
                    total_create = 100
                    for x in range(1, 1000):
                        try:
                            # Create Ticket
                            await page.click("button:has-text('Create Ticket')", timeout=5000)

                            # Fill Form
                            await page.fill("input[name='name']", f"Eylan{x}", timeout=3000)
                            await page.fill("input[name='title']", ''.join(random.choices("ABCDEFGHJKL", k=10)),
                                            timeout=3000)

                            type_choice = random.choice(["Support", "Customization"])
                            await page.click(f'span.ant-radio-label:has-text("{type_choice}")', timeout=3000)

                            await page.fill(
                                "textarea[name='description']",
                                ''.join(random.choices(string.ascii_letters + string.digits, k=20)),
                                timeout=3000
                            )

                            await asyncio.sleep(random.uniform(0.5, 1.0))

                            # Click Create
                            await page.get_by_role("button", name="Create", exact=True).click()
                            await asyncio.sleep(random.uniform(3, 5))

                            # Handle Swal2 Warning Popup
                            popup = page.locator("div.swal2-popup.swal2-modal.swal2-icon-warning")
                            try:
                                await popup.wait_for(state="visible", timeout=5000)
                                if await popup.is_visible():
                                    await page.get_by_role("button", name="Cancel", exact=True).click()
                                    print(f"[{x}] ⚠️ Warning popup detected and dismissed.")
                            except PlaywrightTimeoutError:
                                print(f"[{x}] ✅ No warning popup appeared.")

                        except PlaywrightTimeoutError as e:
                            print(f"[{x}] ❌ Timeout during ticket creation: {e}")
                        except Exception as e:
                            print(f"[{x}] ❌ Unexpected error: {e}")

                except Exception as e:
                    print(f"🔥 Fatal error in outer try: {e}")
                time.sleep(200)
                await browser.close()

                break

            except Exception as e:
                print(f"❌ Failed with proxy {proxy}: {e}")
                try:
                    await browser.close()
                except:
                    pass
                continue



if __name__ == "__main__":
    asyncio.run(run())

