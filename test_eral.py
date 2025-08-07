import os
import time
import random
import threading
import shutil
import csv
import asyncio
import requests
from datetime import datetime
from queue import Queue, Empty

from dotenv import load_dotenv
from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeoutError
from openpyxl import Workbook, load_workbook

# Constants
EXCEL_FILE = "contacts2.xlsx"
CSV_BACKUP_FILE = "eylan_contacts_backup.csv"
PROXY_FILE = "proxies.txt"
TOTAL_PAGES = 243
NUM_WORKERS = 8
SENDER_FIRSTNAME = "Eylan"
SENDER_LASTNAME = "Stroe"
SENDER_EMAIL = load_dotenv("EMAIL")

# Proxy settings
PROXY_ROTATION_INTERVAL = 3  # Rotate proxy every N successful requests
PROXY_TEST_TIMEOUT = 15  # Timeout for proxy testing
MAX_PROXY_FAILURES = 3  # Max failures before marking proxy as bad

# Create locks for file operations and proxy management
file_lock = threading.Lock()
task_done = False  # Add this global variable


class ProxyManager:
    def __init__(self):
        self.proxy_list = []
        self.working_proxies = Queue()
        self.failed_proxies = set()
        self.proxy_stats = {}
        self.lock = threading.Lock()

    def parse_proxy(self, proxy_string):
        """Parse proxy string and return structured format"""
        parts = proxy_string.strip().split(':')

        if len(parts) == 2:
            # Format: host:port
            return {
                'host': parts[0],
                'port': int(parts[1]),
                'username': None,
                'password': None
            }
        elif len(parts) == 4:
            # Format: host:port:username:password
            return {
                'host': parts[0],
                'port': int(parts[1]),
                'username': parts[2],
                'password': parts[3]
            }
        else:
            raise ValueError(f"Invalid proxy format: {proxy_string}")

    def load_proxies(self):
        """Load and validate proxies from text file"""
        try:
            if not os.path.exists(PROXY_FILE):
                print(f"[PROXY] Warning: {PROXY_FILE} not found. Running without proxies.")
                return []

            with open(PROXY_FILE, 'r', encoding='utf-8') as f:
                proxies = [line.strip() for line in f if line.strip()]

            # Validate proxy format
            valid_proxies = []
            print(f"[PROXY] Validating {len(proxies)} proxy formats...")

            for i, proxy in enumerate(proxies):
                try:
                    parsed = self.parse_proxy(proxy)
                    valid_proxies.append(proxy)
                    self.working_proxies.put(proxy)
                    self.proxy_stats[proxy] = {'success': 0, 'failures': 0}
                    print(f"[PROXY] {i + 1}/{len(proxies)} - Valid format: {parsed['host']}:{parsed['port']}")
                except Exception as e:
                    print(f"[PROXY] {i + 1}/{len(proxies)} - Invalid format: {proxy} ({e})")

            self.proxy_list = valid_proxies
            print(f"[PROXY] Loaded {len(self.proxy_list)} valid proxy formats")
            return self.proxy_list
        except Exception as e:
            print(f"[PROXY] Error loading proxies: {e}")
            return []

    async def test_proxy_with_playwright(self, proxy_string):
        """Test proxy using Playwright (more accurate)"""
        try:
            proxy_config = self.format_proxy_for_playwright(proxy_string)
            if not proxy_config:
                return False

            playwright = await async_playwright().start()

            try:
                browser = await playwright.chromium.launch(
                    headless=False,
                    proxy=proxy_config,
                    args=["--no-sandbox", "--disable-dev-shm-usage"]
                )

                context = await browser.new_context()
                page = await context.new_page()

                # Test with a simple page
                await page.goto("https://httpbin.org/ip", timeout=PROXY_TEST_TIMEOUT * 1000)
                content = await page.content()

                await browser.close()
                await playwright.stop()

                return "origin" in content.lower()

            except Exception:
                try:
                    await browser.close()
                    await playwright.stop()
                except:
                    pass
                return False

        except Exception:
            return False

    def test_proxy_requests(self, proxy):
        """Fallback proxy test using requests (faster but less accurate)"""
        try:
            parsed = self.parse_proxy(proxy)

            if parsed['username'] and parsed['password']:
                proxy_url = f"http://{parsed['username']}:{parsed['password']}@{parsed['host']}:{parsed['port']}"
            else:
                proxy_url = f"http://{parsed['host']}:{parsed['port']}"

            proxy_dict = {
                'http': proxy_url,
                'https': proxy_url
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
        with self.lock:
            try:
                proxy = self.working_proxies.get_nowait()
                self.working_proxies.put(proxy)
                return proxy
            except Empty:
                print("[PROXY] Queue is empty, trying to recover from failed proxies...")
                if self.failed_proxies:
                    failed_copy = self.failed_proxies.copy()
                    self.failed_proxies.clear()

                    for proxy in failed_copy:
                        if self.test_proxy_requests(proxy):
                            self.working_proxies.put(proxy)
                            self.proxy_stats[proxy]['failures'] = 0
                            print(f"[PROXY] ✅ Restored proxy: {proxy}")
                        else:
                            print(f"[PROXY] ❌ Still failed: {proxy}")

                    try:
                        return self.working_proxies.get_nowait()
                    except Empty:
                        print("[PROXY] Still no working proxies after retry.")
                        return None
                print("[PROXY] No working proxies and no failed proxies to retry.")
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
            total_success = sum(stats['success'] for stats in self.proxy_stats.values())
            total_failures = sum(stats['failures'] for stats in self.proxy_stats.values())
            return f"Working: {working}, Failed: {failed}, Success: {total_success}, Failures: {total_failures}"

    def format_proxy_for_playwright(self, proxy_string):
        """Format proxy for Playwright - FIXED VERSION"""
        if not proxy_string:
            return None

        try:
            parsed = self.parse_proxy(proxy_string)

            # Playwright expects this exact format
            proxy_config = {
                "server": f"http://{parsed['host']}:{parsed['port']}"
            }

            # Add authentication if provided
            if parsed['username'] and parsed['password']:
                proxy_config["username"] = parsed['username']
                proxy_config["password"] = parsed['password']

            return proxy_config

        except Exception as e:
            print(f"[PROXY] Error formatting proxy {proxy_string}: {e}")
            return None

    def refill_working_queue_from_list(self):
        self.working_proxies = Queue()
        for proxy in self.proxy_list:
            if proxy not in self.failed_proxies:
                self.working_proxies.put(proxy)

    def proxy_to_string(self, proxy_dict):
        """Convert a proxy dict to string format"""
        if proxy_dict.get('username') and proxy_dict.get('password'):
            return f"{proxy_dict['host']}:{proxy_dict['port']}:{proxy_dict['username']}:{proxy_dict['password']}"
        return f"{proxy_dict['host']}:{proxy_dict['port']}"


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
    """Initialize Playwright browser with retry mechanism - FIXED PROXY IMPLEMENTATION"""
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
                    "--disable-gpu",
                    "--ignore-certificate-errors"
                ]
            }

            # FIXED: Add proxy configuration BEFORE launching browser
            if proxy:
                proxy_config = proxy_manager.format_proxy_for_playwright(proxy)
                if proxy_config:
                    launch_options["proxy"] = proxy_config
                    print(f"[WORKER {worker_id}] Using proxy: {proxy}")
                    print(f"[WORKER {worker_id}] Proxy config: {proxy_config}")
                else:
                    print(f"[WORKER {worker_id}] Failed to format proxy: {proxy}")
                    proxy = None

            browser = await playwright.chromium.launch(**launch_options)

            # Create context with additional options
            context = await browser.new_context(
                viewport={'width': 1920, 'height': 1080},
                user_agent='Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
                geolocation={'latitude': 37.7749, 'longitude': -122.4194},
                permissions=['geolocation'],
                ignore_https_errors=True
            )

            # Test browser with a simple page
            page = await context.new_page()

            # Test proxy functionality
            test_urls = [
                "https://httpbin.org/ip",
                "https://api.ipify.org?format=json"
            ]

            proxy_working = False
            for test_url in test_urls:
                try:
                    print(f"[WORKER {worker_id}] Testing proxy with: {test_url}")
                    await page.goto(test_url, wait_until="networkidle", timeout=30000)
                    content = await page.content()

                    if "origin" in content.lower() or "ip" in content.lower():
                        proxy_working = True
                        print(f"[WORKER {worker_id}] Proxy test successful")
                        break

                except Exception as e:
                    print(f"[WORKER {worker_id}] Proxy test failed for {test_url}: {e}")
                    continue

            if proxy and proxy_working:
                proxy_manager.mark_proxy_success(proxy)
                print(f"[WORKER {worker_id}] Proxy validation successful: {proxy}")
            elif proxy and not proxy_working:
                proxy_manager.mark_proxy_failed(proxy)
                print(f"[WORKER {worker_id}] Proxy validation failed: {proxy}")
                # Continue without proxy for this attempt
                await browser.close()
                await playwright.stop()
                raise Exception(f"Proxy {proxy} not working properly")

            print(f"[WORKER {worker_id}] Browser initialized successfully")
            return playwright, browser, context

        except Exception as e:
            print(f"[WORKER {worker_id}] Attempt {attempt + 1} failed: {e}")
            if proxy and ("proxy" in str(e).lower() or "connection" in str(e).lower()):
                proxy_manager.mark_proxy_failed(proxy)
                print(f"[WORKER {worker_id}] Marking proxy as failed due to connection error: {proxy}")

            if attempt < max_retries - 1:
                wait_time = random.uniform(3, 8) * (attempt + 1)
                print(f"[WORKER {worker_id}] Retrying in {wait_time:.1f}s...")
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

            # Clear and fill form fields
            await page.fill("#firstname", "")
            await page.fill("#firstname", SENDER_FIRSTNAME)
            await asyncio.sleep(0.5)

            await page.fill("#lastname", "")
            await page.fill("#lastname", SENDER_LASTNAME)
            await asyncio.sleep(0.5)

            await page.fill("#txtEmail", "")
            await page.fill("#txtEmail", SENDER_EMAIL)
            await asyncio.sleep(0.5)

            await page.fill("#txtContPhone", "")
            await page.fill("#txtContPhone", phone_num)
            await asyncio.sleep(0.5)

            await page.fill("#text7", "")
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
            if proxy and ("timeout" in str(e).lower() or "connection" in str(e).lower()):
                proxy_manager.mark_proxy_failed(proxy)

            if attempt < max_retries - 1:
                await asyncio.sleep(random.uniform(2, 5))
            else:
                raise


async def scrape_worker_async(worker_id, pages, proxy=None):
    """Async worker task with working proxy rotation and proxy validation"""
    print(f"[WORKER {worker_id}] Starting with pages: {pages}")

    playwright = None
    browser = None
    context = None
    agents_processed = 0
    proxy_rotation_counter = 0

    current_proxy = proxy

    playwright, browser, context = await init_browser_with_retry(worker_id, current_proxy)

    if not browser or not context:
        print(f"[WORKER {worker_id}] Failed to initialize browser. Exiting.")
        return

    try:
        for page_num in pages:
            page_retry_count = 0
            max_page_retries = 3

            while page_retry_count < max_page_retries:
                try:
                    print(f"[WORKER {worker_id}] Processing page {page_num} (Attempt {page_retry_count + 1})")
                    load_url = load_dotenv("URL_TARGET")
                    url = f"{load_url}/{page_num}"
                    page = await context.new_page()
                    await page.goto(url, wait_until="networkidle", timeout=30000)
                    await page.wait_for_selector('article.agent', timeout=20000)
                    await asyncio.sleep(2)

                    articles = await page.query_selector_all('article.agent')
                    print(f"[WORKER {worker_id}] Found {len(articles)} agents on page {page_num}")

                    for i, article in enumerate(articles, 1):
                        agent_retry_count = 0
                        max_agent_retries = 2

                        while agent_retry_count < max_agent_retries:
                            try:
                                # Rotate proxy if needed
                                if (proxy_rotation_counter >= PROXY_ROTATION_INTERVAL and
                                        proxy_manager.working_proxies.qsize() > 1):
                                    print(
                                        f"[WORKER {worker_id}] Rotating proxy after {proxy_rotation_counter} successes...")

                                    try:
                                        await browser.close()
                                        await playwright.stop()
                                    except:
                                        pass
                                    await asyncio.sleep(2)

                                    # Get a new proxy that's not the same
                                    new_proxy = None
                                    for _ in range(5):
                                        candidate = proxy_manager.get_proxy()
                                        if candidate != current_proxy:
                                            new_proxy = candidate
                                            break

                                    if new_proxy:
                                        current_proxy = new_proxy
                                        print(f"[WORKER {worker_id}] Switched to new proxy: {current_proxy}")
                                    else:
                                        print(
                                            f"[WORKER {worker_id}] Could not find different proxy. Retrying with current proxy.")

                                    playwright, browser, context = await init_browser_with_retry(worker_id,
                                                                                                 current_proxy)
                                    if not browser or not context:
                                        print(
                                            f"[WORKER {worker_id}] Failed to reinitialize browser after proxy rotation.")
                                        return

                                    page = await context.new_page()
                                    await page.goto(url, wait_until="networkidle", timeout=30000)
                                    await page.wait_for_selector('article.agent', timeout=20000)
                                    articles = await page.query_selector_all('article.agent')
                                    await asyncio.sleep(2)

                                    if i > len(articles):
                                        print(f"[WORKER {worker_id}] Agent index out of range after rotation.")
                                        break
                                    article = articles[i - 1]

                                    proxy_rotation_counter = 0

                                # Extract and submit form
                                agent_link = await article.query_selector("header h3 a")
                                agent_name = await agent_link.text_content()
                                agent_name = agent_name.strip()

                                email_button = await article.query_selector("header span:nth-child(3)")
                                await email_button.click()
                                await asyncio.sleep(2)

                                phone_num, message, submission_attempts = await submit_form_with_retry(
                                    page, worker_id, agent_name, current_proxy
                                )

                                save_to_excel(
                                    [agent_name, SENDER_FIRSTNAME, SENDER_LASTNAME, SENDER_EMAIL, phone_num, message],
                                    worker_id, page_num, current_proxy, "SUCCESS", submission_attempts
                                )

                                agents_processed += 1
                                proxy_rotation_counter += 1

                                print(f"[WORKER {worker_id}] SUCCESS: {agent_name} (Total: {agents_processed})")
                                print(f"[PROXY STATS] {proxy_manager.get_stats()}")

                                await asyncio.sleep(random.uniform(3, 6))
                                break

                            except Exception as e:
                                print(f"[WORKER {worker_id}] Agent {i}/{len(articles)} error: {e}")
                                agent_retry_count += 1
                                if agent_retry_count >= max_agent_retries:
                                    # Get agent name if possible
                                    try:
                                        agent_link = await article.query_selector("header h3 a")
                                        agent_name = await agent_link.text_content()
                                        agent_name = agent_name.strip()
                                    except:
                                        agent_name = f"Unknown Agent {i}"

                                    save_to_excel(
                                        [agent_name, SENDER_FIRSTNAME, SENDER_LASTNAME, SENDER_EMAIL, "", ""],
                                        worker_id, page_num, current_proxy, "FAILED", agent_retry_count
                                    )

                    print(f"[WORKER {worker_id}] Completed page {page_num}")
                    break

                except Exception as e:
                    print(f"[WORKER {worker_id}] Page {page_num} error: {e}")
                    page_retry_count += 1
                    if page_retry_count >= max_page_retries:
                        print(f"[WORKER {worker_id}] Max retries reached for page {page_num}")

                finally:
                    try:
                        await page.close()
                    except:
                        pass

                await asyncio.sleep(random.uniform(3, 6))

    except Exception as e:
        print(f"[WORKER {worker_id}] Fatal error: {e}")

    finally:
        try:
            if browser:
                await browser.close()
                print(f"[WORKER {worker_id}] Browser closed")
        except:
            pass
        try:
            if playwright:
                await playwright.stop()
                print(f"[WORKER {worker_id}] Playwright stopped")
        except:
            pass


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


async def test_all_proxies_with_playwright():
    """Test all loaded proxies with Playwright for better accuracy, including actual site access"""
    print("[PROXY] Testing all proxies with Playwright (real-site check)...")
    working_count = 0

    # Get all proxies from the queue
    all_proxies = []
    temp_queue = Queue()

    while not proxy_manager.working_proxies.empty():
        try:
            proxy = proxy_manager.working_proxies.get_nowait()
            all_proxies.append(proxy)
        except Empty:
            break

    # Test each proxy
    for i, proxy in enumerate(all_proxies):
        try:
            print(f"[PROXY] Testing {i + 1}/{len(all_proxies)}: {proxy}")
            playwright = await async_playwright().start()
            proxy_config = proxy_manager.format_proxy_for_playwright(proxy)

            if not proxy_config:
                print(f"[PROXY] ✗ Invalid format: {proxy}")
                proxy_manager.failed_proxies.add(proxy)
                await playwright.stop()
                continue

            browser = await playwright.chromium.launch(
                headless=True,
                proxy=proxy_config,
                args=["--no-sandbox", "--disable-dev-shm-usage", "--ignore-certificate-errors"]
            )

            context = await browser.new_context(ignore_https_errors=True)
            page = await context.new_page()

            # Test directly against the target domain
            try:
                await page.goto("https://www.theagencyre.com/real-estate-agents/sort-n/", timeout=15000)
                html = await page.content()
                if "real estate agents" in html.lower() or "agent" in html.lower():
                    temp_queue.put(proxy)
                    proxy_manager.proxy_stats[proxy]['success'] += 1
                    working_count += 1
                    print(f"[PROXY] ✓ Working (real-site): {proxy}")
                else:
                    proxy_manager.failed_proxies.add(proxy)
                    print(f"[PROXY] ✗ Unexpected content: {proxy}")
            except Exception as e:
                proxy_manager.failed_proxies.add(proxy)
                print(f"[PROXY] ✗ Page load failed: {proxy} ({e})")

            await browser.close()
            await playwright.stop()

        except Exception as e:
            proxy_manager.failed_proxies.add(proxy)
            print(f"[PROXY] ✗ Launch error: {proxy} ({e})")
            try:
                await browser.close()
                await playwright.stop()
            except:
                pass

    # Update working proxies queue
    proxy_manager.working_proxies = temp_queue
    print(f"[PROXY] Playwright validation complete: {working_count}/{len(all_proxies)} usable")
    return working_count


async def main():
    """Main async function that orchestrates multiple concurrent workers"""
    global task_done
    print("[INIT] Starting enhanced Playwright scraper with async workers...")

    # Load and test proxies
    loaded_proxies = proxy_manager.load_proxies()

    if loaded_proxies:
        print("[INIT] Running additional Playwright proxy validation...")
        working_count = await test_all_proxies_with_playwright()
        print(f"[INIT] Final proxy status: {working_count} working proxies")
    else:
        print("[INIT] No proxies loaded, running without proxy support")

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

    # Page distribution
    page_chunks = split_pages(TOTAL_PAGES, NUM_WORKERS)
    print(f"[INIT] Page distribution: {page_chunks}")
    print(f"[INIT] Proxy rotation interval: every {PROXY_ROTATION_INTERVAL} successful requests")
    print(f"[PROXY STATS] {proxy_manager.get_stats()}")

    start_time = datetime.now()

    # Create async tasks for all workers
    tasks = []
    for i, chunk in enumerate(page_chunks):
        # Try to get an initial proxy for each worker
        current_proxy = None
        max_proxy_attempts = 5

        for _ in range(max_proxy_attempts):
            proxy_candidate = proxy_manager.get_proxy()
            if proxy_candidate:
                current_proxy = proxy_candidate
                print(f"[WORKER {i + 1}] Got proxy: {current_proxy}")
                break
            await asyncio.sleep(1)

        if not current_proxy:
            print(f"[WORKER {i + 1}] ❌ No proxy available. Running without proxy.")

        # Create async task for this worker
        task = asyncio.create_task(scrape_worker_async(i + 1, chunk, current_proxy))
        tasks.append(task)

        # Stagger worker starts
        if i < len(page_chunks) - 1:  # Don't sleep after the last worker
            await asyncio.sleep(10)

        print(f"[INIT] Started worker {i + 1}")

    print(f"[INIT] All {len(tasks)} async workers started")

    # Wait for all workers to complete
    completed_tasks = await asyncio.gather(*tasks, return_exceptions=True)

    # Check for any exceptions
    for i, result in enumerate(completed_tasks):
        if isinstance(result, Exception):
            print(f"[INIT] Worker {i + 1} completed with exception: {result}")
        else:
            print(f"[INIT] Worker {i + 1} completed successfully")

    task_done = True
    elapsed = datetime.now() - start_time
    print(f"[COMPLETED] All workers finished in {elapsed}")
    print(f"[COMPLETED] Data saved to: {EXCEL_FILE}")
    print(f"[COMPLETED] Backup saved to: {CSV_BACKUP_FILE}")
    print("[COMPLETED] Check files for success.")


# Entry point
if __name__ == "__main__":
    asyncio.run(main())