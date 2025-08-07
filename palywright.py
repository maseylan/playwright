import os
import time
import random
import multiprocessing
import threading
import shutil
import csv
import asyncio
import requests
from multiprocessing import Lock, Manager
from datetime import datetime
from queue import Queue, Empty
from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeoutError
from openpyxl import Workbook, load_workbook

# Constants
EXCEL_FILE = "contacts2.xlsx"
CSV_BACKUP_FILE = "eylan_contacts_backup.csv"
PROXY_FILE = "proxies.txt"
TOTAL_PAGES = 243
NUM_WORKERS = 1
SENDER_FIRSTNAME = "Eylan"
SENDER_LASTNAME = "Stroe"
SENDER_EMAIL = "maseylanstore@gmail.com"

# Proxy settings
PROXY_ROTATION_INTERVAL = 3  # Rotate proxy every N successful requests
PROXY_TEST_TIMEOUT = 15  # Timeout for proxy testing
MAX_PROXY_FAILURES = 3  # Max failures before marking proxy as bad

# Create locks for file operations and proxy management
file_lock = Lock()


class ProxyManager:
    def __init__(self):
        self.proxy_list = []
        self.working_proxies = Queue()
        self.failed_proxies = set()
        self.proxy_stats = {}
        self.lock = threading.Lock()

    def load_proxies(self):
        """Load and validate proxies from text file"""
        try:
            if not os.path.exists(PROXY_FILE):
                print(f"[PROXY] Warning: {PROXY_FILE} not found. Running without proxies.")
                return []

            with open(PROXY_FILE, 'r', encoding='utf-8') as f:
                proxies = [line.strip() for line in f if line.strip()]

            # Validate and test proxies
            valid_proxies = []
            print(f"[PROXY] Testing {len(proxies)} proxies...")

            for i, proxy in enumerate(proxies):
                if ':' in proxy and self.test_proxy(proxy):
                    valid_proxies.append(proxy)
                    self.working_proxies.put(proxy)
                    self.proxy_stats[proxy] = {'success': 0, 'failures': 0}
                    print(f"[PROXY] {i + 1}/{len(proxies)} - Valid: {proxy}")
                else:
                    print(f"[PROXY] {i + 1}/{len(proxies)} - Invalid/Failed: {proxy}")

            self.proxy_list = valid_proxies
            print(f"[PROXY] Loaded {len(self.proxy_list)} working proxies")
            return self.proxy_list
        except Exception as e:
            print(f"[PROXY] Error loading proxies: {e}")
            return []

    def test_proxy(self, proxy):
        """Test if proxy is working"""
        try:
            proxy_dict = {
                'http': f'http://{proxy}',
                'https': f'http://{proxy}'
            }
            response = requests.get(
                'https://httpbin.org/ip',
                proxies=proxy_dict,
                timeout=PROXY_TEST_TIMEOUT
            )
            return response.status_code == 200
        except:
            return False

    def get_proxy(self):
        """Get next working proxy"""
        with self.lock:
            try:
                proxy = self.working_proxies.get_nowait()
                # Put it back at the end of queue for rotation
                self.working_proxies.put(proxy)
                return proxy
            except Empty:
                # If no proxies available, try to reload failed ones
                if self.failed_proxies:
                    print("[PROXY] No working proxies, testing failed ones...")
                    failed_copy = self.failed_proxies.copy()
                    self.failed_proxies.clear()

                    for proxy in failed_copy:
                        if self.test_proxy(proxy):
                            self.working_proxies.put(proxy)
                            self.proxy_stats[proxy]['failures'] = 0
                            print(f"[PROXY] Restored: {proxy}")

                    try:
                        return self.working_proxies.get_nowait()
                    except Empty:
                        return None
                return None

    def mark_proxy_failed(self, proxy):
        """Mark proxy as failed"""
        with self.lock:
            if proxy in self.proxy_stats:
                self.proxy_stats[proxy]['failures'] += 1

                if self.proxy_stats[proxy]['failures'] >= MAX_PROXY_FAILURES:
                    self.failed_proxies.add(proxy)
                    print(f"[PROXY] Marked as failed: {proxy}")

                    # Remove from working queue
                    temp_queue = Queue()
                    while not self.working_proxies.empty():
                        try:
                            p = self.working_proxies.get_nowait()
                            if p != proxy:
                                temp_queue.put(p)
                        except Empty:
                            break

                    self.working_proxies = temp_queue

    def mark_proxy_success(self, proxy):
        """Mark proxy as successful"""
        with self.lock:
            if proxy in self.proxy_stats:
                self.proxy_stats[proxy]['success'] += 1
                self.proxy_stats[proxy]['failures'] = 0

    def get_stats(self):
        """Get proxy statistics"""
        with self.lock:
            working = self.working_proxies.qsize()
            failed = len(self.failed_proxies)
            return f"Working: {working}, Failed: {failed}"

    def format_proxy_for_playwright(self, proxy):
        """Format proxy for Playwright"""
        if not proxy:
            return None

        parts = proxy.split(':')
        if len(parts) == 2:
            return {
                "server": f"http://{proxy}",
            }
        elif len(parts) == 4:  # With auth
            return {
                "server": f"http://{parts[0]}:{parts[1]}",
                "username": parts[2],
                "password": parts[3]
            }
        return None


# Global proxy manager
proxy_manager = ProxyManager()


def setup_excel():
    """Create Excel file if it doesn't exist or fix if corrupted"""
    try:
        if os.path.exists(EXCEL_FILE):
            # Test if file is readable
            wb = load_workbook(EXCEL_FILE)
            wb.close()
            print(f"[EXCEL] Using existing file: {EXCEL_FILE}")
        else:
            raise FileNotFoundError("File doesn't exist")
    except Exception as e:
        print(f"[EXCEL] File issue detected: {e}")
        print("[EXCEL] Creating new file...")

        # Backup corrupted file if it exists
        if os.path.exists(EXCEL_FILE):
            backup_name = EXCEL_FILE.replace('.xlsx', f'_corrupted_backup_{int(time.time())}.xlsx')
            try:
                os.rename(EXCEL_FILE, backup_name)
                print(f"[EXCEL] Corrupted file backed up as: {backup_name}")
            except:
                try:
                    os.remove(EXCEL_FILE)
                    print("[EXCEL] Removed corrupted file")
                except:
                    pass

        # Create new file
        wb = Workbook()
        ws = wb.active
        ws.title = "Contacts"
        ws.append([
            "Agent Name", "Sender First Name", "Sender Last Name", "Email",
            "Phone Number", "Message", "Timestamp", "Worker ID", "Page Number",
            "Proxy Used", "Success Status", "Retry Count"
        ])
        wb.save(EXCEL_FILE)
        print(f"[EXCEL] New file created: {EXCEL_FILE}")


def setup_csv_backup():
    """Setup CSV backup file"""
    if not os.path.exists(CSV_BACKUP_FILE):
        with open(CSV_BACKUP_FILE, 'w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerow([
                "Agent Name", "Sender First Name", "Sender Last Name", "Email",
                "Phone Number", "Message", "Timestamp", "Worker ID", "Page Number",
                "Proxy Used", "Success Status", "Retry Count"
            ])
        print(f"[CSV] Created backup file: {CSV_BACKUP_FILE}")


def save_to_csv_backup(data, worker_id, page_num, proxy_used="None", success_status="SUCCESS", retry_count=0):
    """Save to CSV backup - always works"""
    try:
        with open(CSV_BACKUP_FILE, 'a', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            row = data + [timestamp, worker_id, page_num, proxy_used, success_status, retry_count]
            writer.writerow(row)
        return True
    except Exception as e:
        print(f"[CSV BACKUP ERROR]: {e}")
        return False


def save_to_excel(data, worker_id=None, page_num=None, proxy_used="None", success_status="SUCCESS", retry_count=0,
                  max_retries=3):
    """Save data to Excel with error handling and CSV fallback"""
    with file_lock:
        for attempt in range(max_retries):
            try:
                timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                data_with_meta = data + [timestamp, worker_id, page_num, proxy_used, success_status, retry_count]

                wb = load_workbook(EXCEL_FILE)
                ws = wb.active
                ws.append(data_with_meta)
                wb.save(EXCEL_FILE)
                wb.close()
                print(f"[WORKER {worker_id}] SAVED to Excel: {data[0]} (Proxy: {proxy_used}, Status: {success_status})")

                # Also save to CSV backup
                save_to_csv_backup(data, worker_id, page_num, proxy_used, success_status, retry_count)
                return True

            except Exception as e:
                print(f"[WORKER {worker_id}] Excel error attempt {attempt + 1}: {e}")
                if attempt < max_retries - 1:
                    time.sleep(1)
                    if "CRC-32" in str(e) or "corrupted" in str(e).lower():
                        print(f"[WORKER {worker_id}] Detected corruption, recreating file...")
                        try:
                            setup_excel()
                        except:
                            pass
                else:
                    print(f"[WORKER {worker_id}] Excel failed, using CSV backup...")
                    save_to_csv_backup(data, worker_id, page_num, proxy_used, success_status, retry_count)
                    return False
        return False


async def init_browser_with_retry(worker_id, proxy=None, max_retries=5):
    """Initialize Playwright browser with retry mechanism"""
    for attempt in range(max_retries):
        try:
            # Stagger initialization
            delay = random.uniform(attempt * 2, (attempt + 1) * 3)
            await asyncio.sleep(delay)
            print(f"[WORKER {worker_id}] Attempt {attempt + 1}, waiting {delay:.1f}s")

            playwright = await async_playwright().start()

            # Browser launch options
            launch_options = {
                "headless": False,
                "args": [
                    "--no-sandbox",
                    "--disable-dev-shm-usage",
                    "--disable-blink-features=AutomationControlled",
                    "--disable-web-security",
                    "--allow-running-insecure-content",
                    "--disable-notifications",
                    "--disable-popup-blocking",
                    "--disable-gpu"
                ]
            }

            # Add proxy if provided
            proxy_config = None
            if proxy:
                proxy_config = proxy_manager.format_proxy_for_playwright(proxy)
                if proxy_config:
                    launch_options["proxy"] = proxy_config
                    print(f"[WORKER {worker_id}] Using proxy: {proxy}")

            browser = await playwright.chromium.launch(**launch_options)

            # Create context with additional options
            context = await browser.new_context(
                viewport={'width': 1920, 'height': 1080},
                user_agent='Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
                geolocation={'latitude': 37.7749, 'longitude': -122.4194},
                permissions=['geolocation']
            )

            # Test browser with a simple page
            page = await context.new_page()
            await page.goto("https://httpbin.org/ip", wait_until="networkidle", timeout=30000)

            if proxy:
                proxy_manager.mark_proxy_success(proxy)
                print(f"[WORKER {worker_id}] Proxy test successful: {proxy}")

            print(f"[WORKER {worker_id}] Browser initialized successfully")
            return playwright, browser, context

        except Exception as e:
            print(f"[WORKER {worker_id}] Attempt {attempt + 1} failed: {e}")
            if proxy and "proxy" in str(e).lower():
                proxy_manager.mark_proxy_failed(proxy)

            if attempt < max_retries - 1:
                wait_time = random.uniform(3, 8) * (attempt + 1)
                await asyncio.sleep(wait_time)
            else:
                raise e


async def submit_form_with_retry(page, worker_id, agent_name, proxy, max_retries=3):
    """Submit form with retry mechanism using Playwright"""
    for attempt in range(max_retries):
        try:
            # Generate unique data for each attempt
            phone_num = " ".join(str(random.randint(0, 9)) for _ in range(12))
            message = f"""Hi {agent_name}

I am Eylan from Indonesia. I have been remotely providing admin assistance to Australia, UK and the US real estate agents for 15 years. For the US, I have worked for real estate investors/wholesalers as well.

I am thankful if you please consider me for a part time or a full time role.

Best regards,
Eylan Stroe"""

            # Wait for form elements to be present
            await page.wait_for_selector("#firstname", timeout=20000)

            # Fill form fields
            await page.fill("#firstname", SENDER_FIRSTNAME)
            await asyncio.sleep(0.5)

            await page.fill("#lastname", SENDER_LASTNAME)
            await asyncio.sleep(0.5)

            await page.fill("#txtEmail", SENDER_EMAIL)
            await asyncio.sleep(0.5)

            await page.fill("#txtContPhone", phone_num)
            await asyncio.sleep(0.5)

            await page.fill("#text7", message)
            await asyncio.sleep(0.5)

            # Check agreement checkbox
            await page.check("#Consent")
            await asyncio.sleep(1)

            # Submit form
            await page.click("a:has-text('Submit')")
            await asyncio.sleep(5)

            # Handle confirmation dialog
            success = False
            try:
                # Wait for success modal
                header = await page.wait_for_selector(
                    "#IBPmodalcontainer div:first-child div:nth-child(2) header div div h2",
                    timeout=10000
                )
                header_text = (await header.text_content()).strip().lower()

                if "thank" in header_text or "success" in header_text:
                    success = True
                    print(f"[WORKER {worker_id}] Form submitted successfully: {header_text}")

                # Click OK button
                await page.click("#IBPmodalcontainer div:first-child div:nth-child(2) div div:nth-child(2) div a")

            except PlaywrightTimeoutError:
                # Try alternative selectors
                try:
                    await page.click("a:has-text('OK')")
                    success = True  # Assume success if we can find OK button
                except:
                    print(f"[WORKER {worker_id}] Could not find confirmation dialog")

            if success:
                if proxy:
                    proxy_manager.mark_proxy_success(proxy)
                return phone_num, message, attempt + 1
            else:
                raise Exception("Form submission not confirmed")

        except Exception as e:
            print(f"[WORKER {worker_id}] Form submission attempt {attempt + 1} failed: {e}")
            if proxy:
                proxy_manager.mark_proxy_failed(proxy)

            if attempt < max_retries - 1:
                await asyncio.sleep(random.uniform(2, 5))
            else:
                raise


async def scrape_worker_async(worker_id, pages):
    """Enhanced async worker task with improved proxy rotation and error handling"""
    print(f"[WORKER {worker_id}] Starting with pages: {pages}")

    playwright = None
    browser = None
    context = None
    current_proxy = None
    agents_processed = 0
    proxy_rotation_counter = 0

    try:
        # Get initial proxy
        current_proxy = proxy_manager.get_proxy()
        playwright, browser, context = await init_browser_with_retry(worker_id, current_proxy)

        for page_num in pages:
            page_retry_count = 0
            max_page_retries = 3

            while page_retry_count < max_page_retries:
                page = None
                try:
                    print(f"[WORKER {worker_id}] Processing page {page_num} (attempt {page_retry_count + 1})")
                    url = f"https://www.theagencyre.com/real-estate-agents/sort-n/{page_num}"

                    page = await context.new_page()
                    await page.goto(url, wait_until="networkidle", timeout=30000)

                    # Wait for agents to load
                    await page.wait_for_selector('article.agent', timeout=20000)
                    await asyncio.sleep(3)

                    # Get all agent articles
                    articles = await page.query_selector_all('article.agent')
                    print(f"[WORKER {worker_id}] Found {len(articles)} agents on page {page_num}")

                    for i, article in enumerate(articles, 1):
                        agent_retry_count = 0
                        max_agent_retries = 2

                        while agent_retry_count < max_agent_retries:
                            try:
                                print(f"[WORKER {worker_id}] Processing agent {i}/{len(articles)} on page {page_num}")

                                # Check if we need to rotate proxy
                                if (current_proxy and proxy_rotation_counter >= PROXY_ROTATION_INTERVAL and
                                        proxy_manager.working_proxies.qsize() > 1):

                                    print(
                                        f"[WORKER {worker_id}] Rotating proxy after {proxy_rotation_counter} requests...")

                                    # Close current browser
                                    await browser.close()
                                    await playwright.stop()
                                    await asyncio.sleep(3)

                                    # Get new proxy and reinitialize
                                    current_proxy = proxy_manager.get_proxy()
                                    playwright, browser, context = await init_browser_with_retry(worker_id,
                                                                                                 current_proxy)
                                    proxy_rotation_counter = 0

                                    # Navigate back to current page
                                    page = await context.new_page()
                                    await page.goto(url, wait_until="networkidle", timeout=30000)
                                    await page.wait_for_selector('article.agent', timeout=20000)
                                    await asyncio.sleep(3)

                                    # Re-find articles
                                    articles = await page.query_selector_all('article.agent')
                                    if i > len(articles):
                                        print(f"[WORKER {worker_id}] Agent index out of range after proxy rotation")
                                        break
                                    article = articles[i - 1]

                                # Extract agent name
                                agent_link = await article.query_selector("header h3 a")
                                agent_name = await agent_link.text_content()
                                agent_name = agent_name.strip()

                                # Click email button
                                email_button = await article.query_selector("header span:nth-child(3)")
                                await email_button.click()

                                # Submit form with retry
                                phone_num, message, submission_attempts = await submit_form_with_retry(
                                    page, worker_id, agent_name, current_proxy
                                )

                                # Save successful submission
                                proxy_used = current_proxy if current_proxy else "None"
                                save_to_excel(
                                    [agent_name, SENDER_FIRSTNAME, SENDER_LASTNAME, SENDER_EMAIL, phone_num, message],
                                    worker_id, page_num, proxy_used, "SUCCESS", submission_attempts
                                )

                                agents_processed += 1
                                proxy_rotation_counter += 1

                                print(f"[WORKER {worker_id}] SUCCESS: {agent_name} (Total: {agents_processed})")
                                print(f"[PROXY STATS] {proxy_manager.get_stats()}")

                                # Random delay between agents
                                await asyncio.sleep(random.uniform(3, 7))
                                break  # Success, exit retry loop

                            except Exception as e:
                                print(
                                    f"[WORKER {worker_id}] Agent {agent_name if 'agent_name' in locals() else 'unknown'} error (attempt {agent_retry_count + 1}): {e}")
                                agent_retry_count += 1

                                if agent_retry_count < max_agent_retries:
                                    # Try with different proxy
                                    if current_proxy:
                                        proxy_manager.mark_proxy_failed(current_proxy)
                                        new_proxy = proxy_manager.get_proxy()
                                        if new_proxy != current_proxy:
                                            await browser.close()
                                            await playwright.stop()
                                            await asyncio.sleep(2)
                                            current_proxy = new_proxy
                                            playwright, browser, context = await init_browser_with_retry(worker_id,
                                                                                                         current_proxy)
                                            page = await context.new_page()
                                            await page.goto(url, wait_until="networkidle", timeout=30000)
                                            await page.wait_for_selector('article.agent',
                                                                         timeout=20000)
                                            articles = await page.query_selector_all(
                                                'article.agent')
                                            if i <= len(articles):
                                                article = articles[i - 1]

                                    await asyncio.sleep(random.uniform(2, 5))
                                else:
                                    # Save failed attempt
                                    agent_name_safe = agent_name if 'agent_name' in locals() else "Unknown Agent"
                                    save_to_excel(
                                        [agent_name_safe, SENDER_FIRSTNAME, SENDER_LASTNAME, SENDER_EMAIL, "", ""],
                                        worker_id, page_num, current_proxy if current_proxy else "None", "FAILED",
                                        agent_retry_count
                                    )
                                    print(
                                        f"[WORKER {worker_id}] FAILED: {agent_name_safe} after {agent_retry_count} attempts")

                    print(f"[WORKER {worker_id}] Completed page {page_num}")
                    break  # Success, exit page retry loop

                except Exception as e:
                    print(f"[WORKER {worker_id}] Page {page_num} error (attempt {page_retry_count + 1}): {e}")
                    page_retry_count += 1

                    if page_retry_count < max_page_retries:
                        # Try with different proxy
                        if current_proxy:
                            proxy_manager.mark_proxy_failed(current_proxy)
                            new_proxy = proxy_manager.get_proxy()
                            if new_proxy:
                                await browser.close()
                                await playwright.stop()
                                await asyncio.sleep(3)
                                current_proxy = new_proxy
                                playwright, browser, context = await init_browser_with_retry(worker_id, current_proxy)

                        await asyncio.sleep(random.uniform(5, 10))
                finally:
                    if page:
                        await page.close()

            # Delay between pages
            await asyncio.sleep(random.uniform(3, 6))

    except Exception as e:
        print(f"[WORKER {worker_id}] Critical error: {e}")
    finally:
        if browser:
            try:
                await browser.close()
                print(f"[WORKER {worker_id}] Browser closed successfully")
            except:
                pass
        if playwright:
            try:
                await playwright.stop()
                print(f"[WORKER {worker_id}] Playwright stopped successfully")
            except:
                pass


def scrape_worker(worker_id, pages):
    """Wrapper function to run async worker in sync context"""
    asyncio.run(scrape_worker_async(worker_id, pages))


def split_pages(total, num):
    """Split pages across workers"""
    avg = total // num
    remainder = total % num
    result = []
    start = 1

    for i in range(num):
        chunk_size = avg + (1 if i < remainder else 0)
        end = start + chunk_size - 1
        result.append(list(range(start, end + 1)))
        start = end + 1

    return result


if __name__ == '__main__':
    print("[INIT] Starting enhanced Playwright scraper with improved proxy rotation...")

    # Load and test proxies
    proxy_manager.load_proxies()

    # Setup files
    setup_excel()
    setup_csv_backup()

    # Install Playwright browsers if needed
    print("[INIT] Checking Playwright browser installation...")
    try:
        import subprocess

        result = subprocess.run(["playwright", "install", "chromium"],
                                capture_output=True, text=True, timeout=60)
        if result.returncode == 0:
            print("[INIT] Playwright browser installation completed")
        else:
            print(f"[INIT] Playwright installation note: {result.stderr}")
    except Exception as e:
        print(f"[INIT] Playwright installation note: {e}")
        print("[INIT] Please run 'playwright install chromium' manually if needed")

    page_chunks = split_pages(TOTAL_PAGES, NUM_WORKERS)
    print(f"[INIT] Page distribution: {page_chunks}")
    print(f"[INIT] Proxy rotation interval: every {PROXY_ROTATION_INTERVAL} successful requests")
    print(f"[PROXY STATS] {proxy_manager.get_stats()}")

    processes = []
    start_time = datetime.now()

    for i, chunk in enumerate(page_chunks):
        p = multiprocessing.Process(target=scrape_worker, args=(i + 1, chunk))
        p.start()
        processes.append(p)
        time.sleep(10)  # Stagger process starts
        print(f"[INIT] Started worker {i + 1}")

    print(f"[INIT] All {len(processes)} worker processes started")

    # Monitor progress
    for i, p in enumerate(processes):
        p.join()
        print(f"[INIT] Worker {i + 1} completed")

    elapsed = datetime.now() - start_time
    print(f"[COMPLETED] All workers finished in {elapsed}")
    print(f"[COMPLETED] Data saved to: {EXCEL_FILE}")
    print(f"[COMPLETED] Backup saved to: {CSV_BACKUP_FILE}")
    print("[COMPLETED] Check files for success/failure status of each submission")