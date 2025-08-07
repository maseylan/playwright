

import asyncio
import random
import time
from playwright.async_api import async_playwright
from pathlib import Path

# === SETTINGS ===
PROXY_FILE = "proxies.txt"
TARGET_URLS = [
    "https://www.theagencyre.com/real-estate-agents/sort-n/"
]

USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/115.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 13_0) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/16.0 Safari/605.1.15",
    "Mozilla/5.0 (X11; Ubuntu; Linux x86_64; rv:102.0) Gecko/20100101 Firefox/102.0",
]

# === Load proxies from file ===
def load_proxies(path: str):
    proxies = []
    with open(path, "r") as f:
        for line in f:
            parts = line.strip().split(":")
            if len(parts) == 4:
                ip, port, user, pwd = parts
                proxies.append({
                    "server": f"http://{ip}:{port}",
                    "username": user,
                    "password": pwd
                })
    return proxies

# === Main form submission ===
async def submit_form(playwright, url, proxy):
    chromium = playwright.chromium

    # Launch browser with proxy
    browser = await chromium.launch(
        proxy={
            "server": proxy["server"],
            "username": proxy["username"],
            "password": proxy["password"]
        },
        headless=False
    )
    context = await browser.new_context(user_agent=random.choice(USER_AGENTS))
    page = await context.new_page()
    # time.sleep(20000)
    try:
        print(f"[+] Visiting {url} using proxy {proxy['server']}")
        await page.goto(url)
        time.sleep(10000)
        # Wait for form
        await page.wait_for_selector('input[name="name"]', timeout=10000)

        # Fill form
        await page.fill('input[name="name"]', "John Doe")
        await page.fill('input[name="email"]', "john.doe@example.com")
        await page.fill('input[name="phone"]', "1234567890")
        await page.fill('textarea[name="message"]', "Hi, I'm interested in your services.")

        # Submit
        await page.click('button[type="submit"]')
        await page.wait_for_timeout(3000)

        print(f"[✓] Submitted form on {url}")
    except Exception as e:
        print(f"[x] Error on {url} with proxy {proxy['server']}: {e}")
    finally:
        await browser.close()

# === Run loop with proxy rotation ===
async def main():
    proxies = load_proxies(PROXY_FILE)
    if not proxies:
        print("No proxies found.")
        return

    async with async_playwright() as playwright:
        for idx, url in enumerate(TARGET_URLS):
            proxy = proxies[idx % len(proxies)]
            await submit_form(playwright, url, proxy)
            wait = random.uniform(5, 10)
            print(f"[*] Waiting {wait:.1f}s before next request...\n")
            time.sleep(wait)

if __name__ == "__main__":
    asyncio.run(main())
