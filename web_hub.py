import asyncio
import time

from playwright.async_api import async_playwright
import random
import os

# === CONFIG ===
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
                time.sleep(20000)
                print(f"✅ Successfully loaded: {page.url}")

                await page.screenshot(path=f"screenshot_{attempt + 1}.png")
                #Login Page
                await page.fill('input[name="email"]', 'stgtilhub2@yopmail.com')
                await page.fill('input[name="password"]','12345678')
                await page.click('button[type="submit"]')
                await page.click('a[href="/admin/user"]')

                total_create = 100
                for x in range(99,1000) :
                    #Create User
                    await page.click("button:has-text('Create')")

                    #Form Input
                    await page.fill("input[name='name']",f"Eylan{x}")
                    await page.fill("input[name='mobile']","08" + ''.join(random.choices("0123456789", k=10)))
                    password = "12345678"
                    await page.fill("input[name='email']",f"testereylan{x}@yopmail.com")
                    await page.fill("input[name='password']",password)
                    await page.fill("input[name='confirmPassword']", password)
                    await page.click('//html/body/div[3]/div/div[2]/div/div[1]/div/div[3]/button[2]')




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

