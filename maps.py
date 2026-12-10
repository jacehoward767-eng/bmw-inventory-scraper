"""
BMW Dealership Inventory Scraper (Cloud & Local Edition)
========================================================
Pulls full inventory from BMW of Des Moines and records:
- Vehicle details (year, make, model, trim, color, VIN, price, mileage)
- Days on lot (calculated from listing date)
- 7-day view count (scraped from rendered vehicle page via Selenium)
- Photo count and a "Needs Photos?" flag (< 20 images = needs shooting)
- Excludes "In Transit" and "In Production" units (via API and DOM inspection)
- Condition mapped to "New", "Used", "Certified", or "Retired Service Loaner"
- A "Changes" sheet comparing today vs the most recent healthy previous report
- Outputs 'inventory.json' for iPhone / Siri / Apple Shortcuts integration

Requirements:
    pip install requests pandas xlsxwriter openpyxl selenium webdriver-manager python-dateutil

Run:
    python maps.py
"""

import os
import re
import time
import glob
import json
import random
from datetime import datetime, timezone
import pandas as pd

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from webdriver_manager.chrome import ChromeDriverManager

# ─── CONFIGURATION ────────────────────────────────────────────────────────────
BASE_URL         = "https://www.bmwdesmoines.com"
API_URL          = f"{BASE_URL}/api/widget/ws-inv-data/getInventory"
DEALER_SITE_ID   = "bmwofdesmoines"
OUTPUT_FOLDER    = "BMW_Inventory_Reports"
JSON_OUTPUT      = "inventory.json"
PAGE_LOAD_WAIT   = 20     # seconds to poll AFTER full page load for async view badge
REQUEST_DELAY    = 2.5    # seconds between vehicle page loads (base)
PHOTO_THRESHOLD  = 20     # vehicles with fewer photos than this need shooting
RECYCLE_EVERY    = 40     # restart Chrome every N vehicles to keep cookies/RAM fresh
MAX_VDP_RETRIES  = 3      # retries per vehicle if blocked or views fail to load

PROXY = None

SUV_PREFIXES = ["X1", "X2", "X3", "X4", "X5", "X6", "X7", "XM", "IX"]
# ──────────────────────────────────────────────────────────────────────────────


def jitter_delay(base: float = REQUEST_DELAY):
    """Sleep for base seconds ± up to 40% to avoid rhythmic bot signatures."""
    spread = base * 0.4
    time.sleep(max(0.5, base + random.uniform(-spread, spread)))


def clean_num(val) -> int | None:
    """Helper to extract a pure integer from strings like '$99,980' or '3,930 miles'."""
    if val is None:
        return None
    cleaned = re.sub(r"[^\d.]", "", str(val))
    try:
        n = int(float(cleaned))
        return n if n > 0 else None
    except (ValueError, TypeError):
        return None


def build_driver() -> webdriver.Chrome:
    """Builds a headless Chrome instance with a clean fingerprint and full page load."""
    opts = Options()
    opts.add_argument("--headless=new")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    opts.add_argument("--disable-gpu")
    opts.add_argument("--disable-extensions")
    opts.add_argument("--window-size=1920,1080")
    opts.add_argument("--disable-blink-features=AutomationControlled")
    opts.add_experimental_option("excludeSwitches", ["enable-automation"])
    opts.add_experimental_option("useAutomationExtension", False)

    if PROXY:
        opts.add_argument(f"--proxy-server={PROXY}")

    service = Service(ChromeDriverManager().install())
    driver  = webdriver.Chrome(service=service, options=opts)
    driver.set_page_load_timeout(45)
    driver.set_script_timeout(25)

    # Match the real Chrome version instead of hardcoding an outdated UA
    real_ua = driver.execute_script("return navigator.userAgent;")
    clean_ua = real_ua.replace("HeadlessChrome", "Chrome")
    driver.execute_cdp_cmd("Network.setUserAgentOverride", {"userAgent": clean_ua})

    driver.execute_cdp_cmd(
        "Page.addScriptToEvaluateOnNewDocument",
        {"source": """
            Object.defineProperty(navigator, 'webdriver', {get: () => undefined});
            window.navigator.chrome = { runtime: {} };
            Object.defineProperty(navigator, 'languages', {get: () => ['en-US', 'en']});
            Object.defineProperty(navigator, 'plugins', {get: () => [1, 2, 3, 4, 5]});
        """},
    )
    return driver


def restart_driver(driver: webdriver.Chrome | None, warm_up: bool = True) -> webdriver.Chrome:
    """Cleanly closes the current Chrome session and starts a fresh warmed-up session."""
    if driver is not None:
        try:
            driver.quit()
        except Exception:
            pass

    time.sleep(random.uniform(4.0, 7.0))
    new_driver = build_driver()
    if warm_up:
        try:
            new_driver.get(f"{BASE_URL}/new-inventory/")
            time.sleep(5)
        except Exception:
            pass
    return new_driver


def is_blocked_page(driver: webdriver.Chrome) -> bool:
    """Detects Akamai Access Denied, bot challenges, or empty/failed pages."""
    try:
        title = (driver.title or "").lower()
        src = driver.page_source or ""
        src_lower = src.lower()
        if (
            "access denied" in title
            or "access denied" in src_lower[:2000]
            or "edgesuite.net" in src_lower
            or ("reference #" in src_lower and len(src) < 15000)
            or len(src) < 3000
        ):
            return True
    except Exception:
        return True
    return False


def is_transit_or_production_payload(car: dict) -> bool:
    """Checks the initial API item payload for in-transit/production markers."""
    for field in ["status", "inventoryStatus", "availability", "merchandisingStatus", "orderStatus"]:
        val = str(car.get(field, "")).lower()
        if any(term in val for term in ["transit", "production", "preorder", "build", "order"]):
            return True

    for attr in car.get("attributes", []):
        if isinstance(attr, dict):
            name = str(attr.get("name", "")).lower()
            val  = str(attr.get("value", "")).lower()
            if any(term in name for term in ["transit", "production", "status"]):
                if any(term in val for term in ["transit", "production", "true", "yes"]):
                    return True
            if "status" in name and any(term in val for term in ["transit", "production"]):
                return True

    return False


def determine_condition(car: dict, source_category: str) -> str:
    """Standardizes condition to New, Used, Certified, or Retired Service Loaner."""
    if source_category == "auto-rsl":
        return "Retired Service Loaner"

    is_cert = str(car.get("certified", "")).lower() in ["true", "1", "yes"]
    if not is_cert:
        for attr in car.get("attributes", []):
            if isinstance(attr, dict):
                name = str(attr.get("name", "")).lower()
                val  = str(attr.get("value", "")).lower()
                if "certified" in name and val in ["true", "yes", "1"]:
                    is_cert = True
                    break

    if is_cert:
        return "Certified"

    raw_cond = str(car.get("condition", "")).strip().lower()
    if "cert" in raw_cond:
        return "Certified"
    elif "new" in raw_cond:
        return "New"
    elif "used" in raw_cond:
        return "Used"

    return "Used" if source_category == "auto-used" else "New"


def fetch_inventory(driver: webdriver.Chrome) -> list:
    """
    Fetches inventory via the DDC API by executing fetch() inside
    an active Chrome session to inherit valid Akamai bot-verification cookies.
    """
    print(f"Connecting to {DEALER_SITE_ID} via Chrome session...")
    warm_url = f"{BASE_URL}/new-inventory/"
    print(f"  Warming up browser on {warm_url} ...")
    driver.get(warm_url)
    time.sleep(6)

    full_inventory = []
    seen_vins = set()
    skipped_transit_count = 0

    endpoints = [
        {"alias": "INVENTORY_LISTING_DEFAULT_AUTO_NEW",     "config_id": "auto-new"},
        {"alias": "INVENTORY_LISTING_DEFAULT_AUTO_USED",    "config_id": "auto-used"},
        {"alias": "SITEBUILDER_RETIRED_SERVICE_LOANERS_1",  "config_id": "auto-rsl"},
    ]

    fetch_script = """
    const url = arguments[0];
    const payload = arguments[1];
    const callback = arguments[arguments.length - 1];

    fetch(url, {
        method: 'POST',
        headers: {
            'Content-Type': 'application/json',
            'Accept': 'application/json, text/plain, */*'
        },
        body: JSON.stringify(payload)
    })
    .then(async response => {
        const text = await response.text();
        try {
            const data = JSON.parse(text);
            callback({status: response.status, data: data});
        } catch(e) {
            callback({status: response.status, rawText: text, error: 'JSON parse error'});
        }
    })
    .catch(err => {
        callback({status: 0, error: err.toString()});
    });
    """

    for ep in endpoints:
        label = ep["config_id"]
        print(f"\n  Fetching {label} inventory...")

        offset = 0
        page_size = 36

        while True:
            print(f"    -> Pulling offset {offset}...", end=" ", flush=True)
            payload = {
                "siteId":              DEALER_SITE_ID,
                "locale":              "en_US",
                "pageAlias":           ep["alias"],
                "widgetName":          "ws-inv-data",
                "inventoryParameters": {
                    "start":       str(offset),
                    "firstRecord": str(offset),
                },
                "preferences": {
                    "pageSize":          str(page_size),
                    "includePricing":    True,
                    "listing.config.id": label,
                },
            }

            success = False
            items = []
            for attempt in range(1, 4):
                try:
                    res = driver.execute_async_script(fetch_script, API_URL, payload)
                    status = res.get("status")
                    if status == 200:
                        items = res.get("data", {}).get("inventory", [])
                        success = True
                        break
                    else:
                        err_msg = res.get("error") or f"HTTP {status}"
                        print(f"(Attempt {attempt} failed: {err_msg})", end=" ")
                        time.sleep(attempt * 4)
                except Exception as e:
                    print(f"(Attempt {attempt} driver error: {e})", end=" ")
                    time.sleep(attempt * 4)

            if not success:
                print("Failed after 3 attempts. Stopping pagination for this category.")
                break

            if items:
                new_items_added = 0
                for v in items:
                    vin = v.get("vin")
                    if not vin or vin in seen_vins:
                        continue

                    if is_transit_or_production_payload(v):
                        skipped_transit_count += 1
                        continue

                    v["_source_category"] = label
                    full_inventory.append(v)
                    seen_vins.add(vin)
                    new_items_added += 1

                print(f"Found {new_items_added} eligible vehicles.")

                if len(items) < page_size:
                    print("    -> End of category reached.")
                    break

                offset += page_size
                jitter_delay(1.5)
            else:
                print("0 vehicles found (End of category).")
                break

    if skipped_transit_count > 0:
        print(f"\n  [Filter Notice] Skipped {skipped_transit_count} vehicles listed as In Transit/Production during API pull.")

    return full_inventory


# ─── SELENIUM / VIEW COUNT, PRICE, & PAGE-LEVEL TRANSIT CHECK ─────────────────

def get_page_metrics(driver: webdriver.Chrome, url: str) -> tuple[str, str, bool, str]:
    """
    Visits the live vehicle detail page (VDP) and returns:
    (views, price, is_in_transit, status)
    where status is 'ok', 'blocked', or 'error'.
    """
    views = "N/A"
    price = "Call"
    is_in_transit = False

    try:
        driver.get(url)

        # 1. Wait for FULL page load before starting the view-badge timer
        try:
            WebDriverWait(driver, 20).until(
                lambda d: d.execute_script("return document.readyState === 'complete'")
            )
        except Exception:
            pass

        # 2. Check for Akamai block or empty page immediately
        if is_blocked_page(driver):
            return "N/A", "Call", False, "blocked"

        # 3. Check In-Transit / PreOrder Markers
        try:
            dl_status = driver.execute_script("""
                const v = window.DDC?.dataLayer?.vehicles?.[0];
                return (v?.status || '') + ' ' + (v?.inventoryStatus || '');
            """)
            if any(term in str(dl_status).lower() for term in ["transit", "production", "preorder"]):
                return "N/A", "Call", True, "ok"
        except Exception:
            pass

        try:
            badges = driver.find_elements(By.CSS_SELECTOR, ".in-transit, [class*='transit'], [title*='In Transit']")
            if badges:
                return "N/A", "Call", True, "ok"
        except Exception:
            pass

        # Nudge scroll slightly to trigger any lazy/intersection-observer widgets
        try:
            driver.execute_script("window.scrollTo(0, 150);")
        except Exception:
            pass

        # 4. Poll for the async view badge inside ws-vehicle-title & analytics selectors
        view_selectors = [
            "#vehicle-title1-app-root .additional-details li",
            "#vehicle-title1-app-root .highlight-badge",
            ".vdp-analytics-badge",
            "[class*='shopper-activity']",
            "[class*='vehicle-views']",
            "[class*='view-count']",
            "[data-views]",
            ".additional-details li",
            ".highlight-badge",
        ]

        poll_start = time.time()
        max_poll = PAGE_LOAD_WAIT

        while time.time() - poll_start < max_poll:
            # A) Check JS tracking objects
            try:
                js_views = driver.execute_script("""
                    return window.DDC?.trackingData?.recentViews?.total ||
                           window.DDC?.trackingData?.viewCount ||
                           window.digitalData?.page?.pageInfo?.analyticsViews;
                """)
                if js_views and str(js_views).isdigit():
                    views = str(js_views)
                    break
            except Exception:
                pass

            # B) Check rendered text of the vehicle-title widget directly
            try:
                title_text = driver.execute_script("""
                    const el = document.querySelector('#vehicle-title1-app-root');
                    return el ? el.innerText : '';
                """) or ""
                m = re.search(r"(\d+)\s+(?:people\s+have\s+viewed|views?)", title_text, re.IGNORECASE)
                if m and int(m.group(1)) > 0:
                    views = m.group(1)
                    break
            except Exception:
                pass

            # C) Check specific DOM badge selectors
            for css in view_selectors:
                try:
                    elements = driver.find_elements(By.CSS_SELECTOR, css)
                    for el in elements:
                        txt = el.text or el.get_attribute("data-views") or ""
                        if "view" in txt.lower() or el.get_attribute("data-views"):
                            num = re.search(r"\d+", txt)
                            if num and int(num.group(0)) > 0:
                                views = num.group(0)
                                break
                except Exception:
                    continue
                if views != "N/A":
                    break

            if views != "N/A":
                break

            time.sleep(0.5)

        source = driver.page_source

        # Secondary transit check from raw HTML
        if "PreOrder" in source or re.search(r'"status"\s*:\s*"In Transit"', source, re.IGNORECASE):
            return "N/A", "Call", True, "ok"

        # Regex fallback across page source
        if views == "N/A":
            for pattern in [
                r'"recentViews"\s*:\s*\{\s*"total"\s*:\s*(\d+)',
                r'"viewCount"\s*:\s*(\d+)',
                r'(\d+)\s+(?:people\s+)?(?:have\s+)?(?:viewed?|views?)\s+(?:this\s+)?(?:vehicle\s+)?in\s+the\s+(?:past|last)\s+7\s+days',
                r'(\d+)\s+views?\s+(?:in\s+)?(?:last|past)\s+7\s+days',
                r'7[- ]day\s+views?[:\s]+(\d+)',
            ]:
                m = re.search(pattern, source, re.IGNORECASE)
                if m:
                    views = m.group(1)
                    break

        # Only mark "< 5" if the page fully loaded AND hydrated the title widget
        if views == "N/A" and ("vehicleViews_minimumViews" in source or "#vehicle-title1-app-root" in source):
            views = "< 5"

        # 5. Extract Live Price
        try:
            dl_price = driver.execute_script("""
                const v = window.DDC?.dataLayer?.vehicles?.[0];
                if (!v) return null;
                return v.internetPrice || v.askingPrice || v.salePrice || v.retailValue || v.msrp;
            """)
            n = clean_num(dl_price)
            if n and n > 5000:
                price = f"${n:,}"
        except Exception:
            pass

        if price == "Call":
            css_selectors = [
                ".price-summary__final-price-value",
                ".final-price .value",
                ".price-summary__final-price",
                ".salePrice .value",
                ".internetPrice .value",
                ".retailValue .value",
                ".price-value",
                "[data-price]",
            ]
            for sel in css_selectors:
                try:
                    for el in driver.find_elements(By.CSS_SELECTOR, sel):
                        txt = el.get_attribute("data-price") or el.text or ""
                        n = clean_num(txt)
                        if n and n > 5000:
                            price = f"${n:,}"
                            break
                except Exception:
                    continue
                if price != "Call":
                    break

        if price == "Call":
            try:
                scripts = driver.find_elements(By.CSS_SELECTOR, "script[type='application/ld+json']")
                for s in scripts:
                    data = json.loads(s.get_attribute("innerHTML") or "{}")
                    offers = data.get("offers", {})
                    if isinstance(offers, dict):
                        n = clean_num(offers.get("price"))
                        if n and n > 5000:
                            price = f"${n:,}"
                            break
            except Exception:
                pass

        if price == "Call":
            for pat in [
                r'"internetPrice"\s*:\s*["\']?\$?([\d,]+)',
                r'"askingPrice"\s*:\s*["\']?\$?([\d,]+)',
                r'"finalPrice"\s*:\s*["\']?\$?([\d,]+)',
                r'"salePrice"\s*:\s*["\']?\$?([\d,]+)',
                r'"price"\s*:\s*["\']?\$?([\d,]+)',
                r'"retailValue"\s*:\s*["\']?\$?([\d,]+)',
                r'"msrp"\s*:\s*["\']?\$?([\d,]+)',
            ]:
                pm = re.search(pat, source, re.IGNORECASE)
                if pm:
                    n = clean_num(pm.group(1))
                    if n and n > 5000:
                        price = f"${n:,}"
                        break

        if views == "N/A" and price == "Call" and "window.DDC" not in source:
            return "N/A", "Call", False, "blocked"

        return views, price, is_in_transit, "ok"

    except Exception as e:
        print(f"[driver error: {str(e).splitlines()[0]}]", end=" ")
        return "N/A", "Call", False, "error"


# ─── DATA HELPERS ─────────────────────────────────────────────────────────────

def get_api_price(car: dict) -> str:
    """Extracts price from the DDC API payload as a reliable fallback."""
    pricing = car.get("pricing") or {}
    candidates = [
        car.get("internetPrice"),
        car.get("askingPrice"),
        car.get("salePrice"),
        car.get("retailValue"),
        car.get("msrp"),
        pricing.get("finalPrice") if isinstance(pricing, dict) else None,
        pricing.get("retailPrice") if isinstance(pricing, dict) else None,
        pricing.get("msrp") if isinstance(pricing, dict) else None,
    ]
    if isinstance(pricing, dict) and isinstance(pricing.get("dprice"), list):
        for item in pricing["dprice"]:
            if isinstance(item, dict) and item.get("value"):
                candidates.append(item["value"])

    for val in candidates:
        n = clean_num(val)
        if n and n > 5000:
            return f"${n:,}"
    return "Call"


def get_attr(car: dict, name: str, fallback: str = "N/A") -> str:
    for attr in car.get("attributes", []):
        if attr.get("name") == name:
            val = attr.get("value")
            return str(val).strip() if val not in (None, "", "null") else fallback
    return fallback


def get_mileage_field(car: dict) -> str:
    """Extracts odometer reading across DDC payload variations."""
    for key in ["odometer", "mileage", "miles"]:
        num = clean_num(car.get(key))
        if num:
            return f"{num:,}"

    for attr in car.get("attributes", []):
        if isinstance(attr, dict):
            name = str(attr.get("name", "")).lower()
            if name in ["odometer", "mileage", "miles", "odometervalue"]:
                num = clean_num(attr.get("value"))
                if num:
                    return f"{num:,}"

    return "N/A"


def get_photo_info(car: dict) -> tuple[int, str]:
    images = car.get("images", [])
    if isinstance(images, dict):
        images = (
            images.get("images")
            or images.get("imageList")
            or (list(images.values())[0] if images else [])
        )
    photo_count  = len(images) if isinstance(images, list) else 0
    needs_photos = "Yes" if photo_count < PHOTO_THRESHOLD else "No"
    return photo_count, needs_photos


def calculate_days_on_lot(car: dict) -> str:
    raw = car.get("inventoryDate")
    if raw:
        try:
            inv_date = datetime.strptime(str(raw), "%b %d, %Y")
            return str(max(0, (datetime.now() - inv_date).days))
        except ValueError:
            pass
        try:
            from dateutil import parser as dateparser
            listed = dateparser.parse(str(raw))
            if listed:
                if listed.tzinfo is None:
                    listed = listed.replace(tzinfo=timezone.utc)
                return str(max((datetime.now(timezone.utc) - listed).days, 0))
        except Exception:
            pass
    return "N/A"


# ─── PROCESSING ───────────────────────────────────────────────────────────────

def process_data(inventory_list: list, driver: webdriver.Chrome) -> tuple[list, webdriver.Chrome]:
    results = []
    total   = len(inventory_list)
    consecutive_failures = 0

    for i, car in enumerate(inventory_list):
        # Periodically recycle Chrome to keep RAM & Akamai cookies healthy
        if i > 0 and i % RECYCLE_EVERY == 0:
            print(f"\n  [Maintenance] Recycling browser session at vehicle {i}/{total}...")
            driver = restart_driver(driver)

        year  = str(car.get("year",  "")).strip()
        make  = str(car.get("make",  "BMW")).strip()
        model = str(car.get("model", "")).strip()
        trim  = str(car.get("trim",  "")).strip()
        vin   = str(car.get("vin",   "N/A")).strip()

        full_name = " ".join(filter(None, [year, make, model, trim]))
        raw_link  = car.get("link", "")
        full_link = (
            f"{BASE_URL}{raw_link}" if raw_link.startswith("/")
            else (raw_link or f"{BASE_URL}/search/index.htm")
        )

        print(f"[{i+1:>3}/{total}] {full_name} ...", end=" ", flush=True)

        views, price, is_in_transit, status = "N/A", "Call", False, "error"

        for attempt in range(1, MAX_VDP_RETRIES + 1):
            views, price, is_in_transit, status = get_page_metrics(driver, full_link)
            if status == "ok":
                consecutive_failures = 0
                break

            consecutive_failures += 1
            wait_sec = min(10 * consecutive_failures, 45)
            print(f"[{status} try {attempt}/{MAX_VDP_RETRIES}, cooling {wait_sec}s & restarting browser...]", end=" ", flush=True)
            time.sleep(wait_sec)
            driver = restart_driver(driver)

        if is_in_transit:
            print("SKIPPED: In Transit / In Production")
            jitter_delay(REQUEST_DELAY)
            continue

        # Fallback to API price if live VDP returned "Call"
        if price == "Call":
            price = get_api_price(car)

        days_on_lot               = calculate_days_on_lot(car)
        photo_count, needs_photos = get_photo_info(car)
        is_suv                    = "SUV" if any(model.upper().startswith(x) for x in SUV_PREFIXES) else "Car"
        mileage                   = get_mileage_field(car)
        condition                 = determine_condition(car, car.get("_source_category", ""))

        views_tag  = f"VIEWS: {views}" if views != "N/A" else "NO VIEWS"
        days_tag   = f"{days_on_lot}d on lot" if days_on_lot != "N/A" else "lot date unknown"
        photos_tag = f"{photo_count} photos" + (" ⚠" if needs_photos == "Yes" else "")
        price_tag  = f"PRICE: {price}"
        print(f"{views_tag}  |  {price_tag}  |  {condition}  |  {days_tag}  |  {photos_tag}")

        results.append({
            "Vehicle":       full_name,
            "Year":          year,
            "Make":          make,
            "Model":         model,
            "Trim":          trim,
            "Type":          is_suv,
            "Condition":     condition,
            "Ext Color":     get_attr(car, "exteriorColor"),
            "Int Color":     get_attr(car, "interiorColor"),
            "Price":         price,
            "Mileage":       mileage,
            "Days on Lot":   days_on_lot,
            "Views (7D)":    views,
            "Photos":        photo_count,
            "Needs Photos?": needs_photos,
            "VIN":           vin,
            "Link":          f'=HYPERLINK("{full_link}","View Vehicle")',
        })

        jitter_delay(REQUEST_DELAY)

    return results, driver


def sort_results(results: list) -> list:
    def sort_key(row):
        v = row.get("Views (7D)", "N/A")
        try:
            return (0, -int(v))
        except (ValueError, TypeError):
            if v == "< 5":
                return (1, -1)
            return (2, 0)
    return sorted(results, key=sort_key)


# ─── CHANGE DETECTION ─────────────────────────────────────────────────────────

def load_previous_report() -> pd.DataFrame | None:
    """
    Loads the most recent healthy previous report.
    Skips any prior report where >20% of Views (7D) are missing/N/A so a
    throttled run never corrupts the Changes tab.
    """
    pattern = os.path.join(OUTPUT_FOLDER, "BMW_Inventory_*.xlsx")
    files   = sorted(glob.glob(pattern), reverse=True)
    if not files:
        return None

    for prev_path in files:
        try:
            df = pd.read_excel(prev_path, sheet_name="Inventory", dtype=str)
            if df.empty or "Views (7D)" not in df.columns:
                continue
            missing_views = df["Views (7D)"].isna() | df["Views (7D)"].isin(["N/A", "nan", ""])
            missing_ratio = missing_views.mean()
            if missing_ratio > 0.20:
                print(f"  Skipping unhealthy previous report ({os.path.basename(prev_path)}: {missing_ratio:.0%} missing views)")
                continue
            print(f"  Previous report found: {os.path.basename(prev_path)}")
            return df
        except Exception as e:
            print(f"  Could not load {os.path.basename(prev_path)}: {e}")
            continue

    return None


def build_changes(today: list, prev_df: pd.DataFrame | None) -> dict:
    today_df = pd.DataFrame(today, dtype=str)
    if prev_df is None:
        return {}

    today_vins = set(today_df["VIN"].dropna())
    prev_vins  = set(prev_df["VIN"].dropna())

    new_vins     = today_vins - prev_vins
    new_arrivals = today_df[today_df["VIN"].isin(new_vins)][
        ["Vehicle", "Condition", "Ext Color", "Days on Lot", "Photos", "Needs Photos?", "VIN", "Link"]
    ].copy()

    sold_vins = prev_vins - today_vins
    sold      = prev_df[prev_df["VIN"].isin(sold_vins)][
        ["Vehicle", "Condition", "Ext Color", "Days on Lot", "VIN"]
    ].copy()

    common_vins = today_vins & prev_vins
    merged = today_df[today_df["VIN"].isin(common_vins)][["VIN", "Vehicle", "Needs Photos?", "Photos"]].merge(
        prev_df[prev_df["VIN"].isin(common_vins)][["VIN", "Needs Photos?", "Photos"]],
        on="VIN", suffixes=("_today", "_prev")
    )
    photos_done = merged[
        (merged["Needs Photos?_prev"] == "Yes") & (merged["Needs Photos?_today"] == "No")
    ][["Vehicle", "Photos_prev", "Photos_today", "VIN"]].copy()
    photos_done.columns = ["Vehicle", "Photos Before", "Photos Now", "VIN"]

    views_merged = today_df[today_df["VIN"].isin(common_vins)][["VIN", "Vehicle", "Views (7D)"]].merge(
        prev_df[prev_df["VIN"].isin(common_vins)][["VIN", "Views (7D)"]],
        on="VIN", suffixes=("_today", "_prev")
    )

    def safe_int(val):
        try:
            return int(val)
        except (ValueError, TypeError):
            return None

    views_merged["views_today"] = views_merged["Views (7D)_today"].apply(safe_int)
    views_merged["views_prev"]  = views_merged["Views (7D)_prev"].apply(safe_int)
    views_merged = views_merged.dropna(subset=["views_today", "views_prev"])
    views_merged["Change"] = views_merged["views_today"] - views_merged["views_prev"]

    views_up   = views_merged[views_merged["Change"] > 0].sort_values("Change", ascending=False)
    views_down = views_merged[views_merged["Change"] < 0].sort_values("Change")

    views_up   = views_up[["Vehicle", "views_prev", "views_today", "Change", "VIN"]].copy()
    views_down = views_down[["Vehicle", "views_prev", "views_today", "Change", "VIN"]].copy()
    for df in [views_up, views_down]:
        df.columns = ["Vehicle", "Views Before", "Views Now", "Change", "VIN"]

    return {
        "new_arrivals": new_arrivals,
        "sold":         sold,
        "photos_done":  photos_done,
        "views_up":     views_up,
        "views_down":   views_down,
    }


# ─── EXCEL & JSON EXPORT ──────────────────────────────────────────────────────

def write_changes_sheet(wb, changes: dict, prev_df: pd.DataFrame | None):
    ws = wb.add_worksheet("Changes")

    title_fmt  = wb.add_format({"bold": True, "font_size": 13, "font_color": "#FFFFFF", "bg_color": "#1C6CC6", "valign": "vcenter", "border": 1})
    subhdr_fmt = wb.add_format({"bold": True, "bg_color": "#D9E1F2", "border": 1, "valign": "vcenter"})
    cell_fmt   = wb.add_format({"border": 1, "valign": "vcenter"})
    green_fmt  = wb.add_format({"border": 1, "valign": "vcenter", "bg_color": "#E2EFDA", "font_color": "#375623"})
    red_fmt    = wb.add_format({"border": 1, "valign": "vcenter", "bg_color": "#FFD7D7", "font_color": "#C00000"})
    gold_fmt   = wb.add_format({"border": 1, "valign": "vcenter", "bg_color": "#FFEB9C", "font_color": "#9C5700", "bold": True})
    pos_fmt    = wb.add_format({"border": 1, "valign": "vcenter", "bg_color": "#E2EFDA", "font_color": "#375623", "num_format": "+#,##0;-#,##0"})
    neg_fmt    = wb.add_format({"border": 1, "valign": "vcenter", "bg_color": "#FFD7D7", "font_color": "#C00000", "num_format": "+#,##0;-#,##0"})

    ws.set_column(0, 0, 38)
    ws.set_column(1, 6, 16)

    row = 0

    if prev_df is None:
        ws.merge_range(row, 0, row, 4, "No previous healthy report found — changes will appear from tomorrow.", title_fmt)
        return

    def write_section(heading: str, df: pd.DataFrame, row_fmt_fn=None):
        nonlocal row
        ws.merge_range(row, 0, row, max(len(df.columns) - 1, 1), heading, title_fmt)
        row += 1
        if df.empty:
            ws.merge_range(row, 0, row, max(len(df.columns) - 1, 1), "None", cell_fmt)
            row += 1
            return
        for c, col in enumerate(df.columns):
            ws.write(row, c, col, subhdr_fmt)
        row += 1
        for _, data_row in df.iterrows():
            for c, (col, val) in enumerate(zip(df.columns, data_row)):
                fmt = row_fmt_fn(col, val) if row_fmt_fn else cell_fmt
                try:
                    ws.write_number(row, c, int(val), fmt)
                except (ValueError, TypeError):
                    ws.write(row, c, str(val) if val is not None else "", fmt)
            row += 1
        row += 1

    def new_fmt(col, val):
        if col == "Needs Photos?":
            return red_fmt if str(val) == "Yes" else green_fmt
        return green_fmt if col == "Vehicle" else cell_fmt

    def views_fmt(col, val):
        if col == "Change":
            try:
                return pos_fmt if int(val) > 0 else neg_fmt
            except (ValueError, TypeError):
                return cell_fmt
        return cell_fmt

    write_section(f"🆕  New Arrivals  ({len(changes['new_arrivals'])} vehicles)",                 changes["new_arrivals"], new_fmt)
    write_section(f"✅  Sold / Removed  ({len(changes['sold'])} vehicles)",                        changes["sold"],         lambda col, val: red_fmt if col == "Vehicle" else cell_fmt)
    write_section(f"📸  Photos Completed Since Last Run  ({len(changes['photos_done'])} vehicles)", changes["photos_done"],  lambda col, val: gold_fmt if col == "Vehicle" else cell_fmt)
    write_section(f"📈  Views Increased  ({len(changes['views_up'])} vehicles)",                   changes["views_up"],     views_fmt)
    write_section(f"📉  Views Decreased  ({len(changes['views_down'])} vehicles)",                 changes["views_down"],   views_fmt)


def export_to_excel(results: list, changes: dict, prev_df: pd.DataFrame | None) -> str:
    os.makedirs(OUTPUT_FOLDER, exist_ok=True)
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M")
    filepath  = os.path.join(OUTPUT_FOLDER, f"BMW_Inventory_{timestamp}.xlsx")

    df = pd.DataFrame(results)

    with pd.ExcelWriter(filepath, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False, sheet_name="Inventory")

        wb = writer.book
        ws = writer.sheets["Inventory"]

        header_fmt            = wb.add_format({"bold": True, "bg_color": "#1C6CC6", "font_color": "#FFFFFF", "border": 1, "align": "center", "valign": "vcenter"})
        cell_fmt              = wb.add_format({"border": 1, "valign": "vcenter"})
        link_fmt              = wb.add_format({"border": 1, "valign": "vcenter", "font_color": "#0563C1", "underline": True})
        num_fmt               = wb.add_format({"border": 1, "valign": "vcenter", "num_format": "#,##0"})
        needs_fmt             = wb.add_format({"border": 1, "valign": "vcenter", "bg_color": "#FFD7D7", "font_color": "#C00000", "bold": True})
        ok_fmt                = wb.add_format({"border": 1, "valign": "vcenter", "bg_color": "#E2EFDA", "font_color": "#375623"})
        used_needs_photos_fmt = wb.add_format({"border": 1, "valign": "vcenter", "bg_color": "#FFEB9C", "font_color": "#9C5700", "bold": True})

        for col_num, col_name in enumerate(df.columns):
            ws.write(0, col_num, col_name, header_fmt)

        numeric_cols     = {"Days on Lot", "Photos"}
        link_col_idx     = df.columns.get_loc("Link")
        needs_photos_idx = df.columns.get_loc("Needs Photos?")
        condition_idx    = df.columns.get_loc("Condition")
        views_idx        = df.columns.get_loc("Views (7D)")

        for row_num, row in enumerate(df.itertuples(index=False), start=1):
            row_condition    = str(row[condition_idx]).lower()
            row_needs_photos = str(row[needs_photos_idx])
            flag_condition   = ("used" in row_condition or "loaner" in row_condition) and row_needs_photos == "Yes"

            for col_num, (col_name, value) in enumerate(zip(df.columns, row)):
                if col_num == link_col_idx:
                    url_match = re.search(r'HYPERLINK\("([^"]+)"', str(value))
                    if url_match:
                        ws.write_url(row_num, col_num, url_match.group(1), link_fmt, "View Vehicle")
                    else:
                        ws.write(row_num, col_num, value, cell_fmt)
                elif col_num == needs_photos_idx:
                    ws.write(row_num, col_num, value, needs_fmt if str(value) == "Yes" else ok_fmt)
                elif col_num == condition_idx:
                    ws.write(row_num, col_num, value, used_needs_photos_fmt if flag_condition else cell_fmt)
                elif col_num == views_idx:
                    try:
                        ws.write_number(row_num, col_num, int(value), num_fmt)
                    except (ValueError, TypeError):
                        ws.write(row_num, col_num, value, cell_fmt)
                elif col_name in numeric_cols:
                    try:
                        ws.write_number(row_num, col_num, int(value), num_fmt)
                    except (ValueError, TypeError):
                        ws.write(row_num, col_num, value, cell_fmt)
                else:
                    ws.write(row_num, col_num, value, cell_fmt)

        num_rows = len(df)
        num_cols = len(df.columns)
        ws.add_table(0, 0, num_rows, num_cols - 1, {
            "name":       "Inventory",
            "style":      "Table Style Medium 2",
            "autofilter": True,
            "columns":    [{"header": c} for c in df.columns],
        })

        col_widths = {
            "Vehicle": 38, "Year": 6, "Make": 8, "Model": 10, "Trim": 18,
            "Type": 6, "Condition": 22, "Ext Color": 18, "Int Color": 18,
            "Price": 12, "Mileage": 12,
            "Days on Lot": 12, "Views (7D)": 12,
            "Photos": 8, "Needs Photos?": 14,
            "VIN": 20, "Link": 16,
        }
        for col_num, col_name in enumerate(df.columns):
            ws.set_column(col_num, col_num, col_widths.get(col_name, 14))

        ws.set_row(0, 20)
        ws.freeze_panes(1, 0)

        write_changes_sheet(wb, changes, prev_df)

    return filepath


def export_to_json(results: list) -> str:
    """Exports a clean JSON file optimized for iPhone Shortcuts / Siri consumption."""
    clean_records = []
    for r in results:
        vin = str(r.get("VIN", "")).strip()
        clean_records.append({
            "yr":           str(r.get("Year", "")),
            "make":         str(r.get("Make", "")),
            "model":        str(r.get("Model", "")),
            "trim":         str(r.get("Trim", "")),
            "cond":         str(r.get("Condition", "")),
            "color":        str(r.get("Ext Color", "")),
            "int":          str(r.get("Int Color", "")),
            "price":        str(r.get("Price", "Call")),
            "miles":        str(r.get("Mileage", "N/A")),
            "views":        str(r.get("Views (7D)", "N/A")),
            "photos":       r.get("Photos", 0),
            "needs_photos": r.get("Needs Photos?", "No"),
            "dol":          str(r.get("Days on Lot", "N/A")),
            "vin6":         vin[-6:] if len(vin) >= 6 else vin,
            "vin":          vin,
        })

    with open(JSON_OUTPUT, "w", encoding="utf-8") as f:
        json.dump(clean_records, f, indent=2)

    return JSON_OUTPUT


# ─── MAIN ─────────────────────────────────────────────────────────────────────

def main():
    start_time = datetime.now()
    print("=" * 60)
    print("  BMW of Des Moines — Inventory Scraper")
    print(f"  Run time: {start_time.strftime('%Y-%m-%d %H:%M')}")
    print("=" * 60)

    print("\n[1/4] Launching headless browser...")
    driver = build_driver()

    try:
        print("\n[2/4] Fetching inventory from dealer API...")
        inventory = fetch_inventory(driver)

        if not inventory:
            print("\nNo inventory returned. Stopping.")
            return

        print(f"\n  Total initial vehicles found: {len(inventory)}")

        print("\n[3/4] Collecting views, live prices & verifying lot availability...")
        results, driver = process_data(inventory, driver)

    finally:
        try:
            driver.quit()
        except Exception:
            pass

    results = sort_results(results)

    print("\n[4/4] Comparing to previous report & saving...")
    prev_df = load_previous_report()
    changes = build_changes(results, prev_df)

    if prev_df is not None:
        print(f"  → {len(changes['new_arrivals'])} new arrivals")
        print(f"  → {len(changes['sold'])} sold / removed")
        print(f"  → {len(changes['photos_done'])} vehicles photos completed")
        print(f"  → {len(changes['views_up'])} vehicles views up, "
              f"{len(changes['views_down'])} views down")
    else:
        print("  → No previous healthy report found. Changes sheet will appear from tomorrow.")

    filepath  = export_to_excel(results, changes, prev_df)
    json_path = export_to_json(results)

    needs_photos_count = sum(1 for r in results if r["Needs Photos?"] == "Yes")
    missing_views_count = sum(1 for r in results if r["Views (7D)"] == "N/A")
    print(f"\n  ✓ Excel Report saved: {filepath}")
    print(f"  ✓ Siri JSON saved: {json_path}")
    print(f"  ✓ {len(results)} physical on-lot vehicles recorded.")
    print(f"  ✓ {len(results) - missing_views_count}/{len(results)} vehicles captured view data ({missing_views_count} N/A).")
    print(f"  ✓ {needs_photos_count} vehicles flagged as needing photos.")

    elapsed = datetime.now() - start_time
    minutes, seconds = divmod(int(elapsed.total_seconds()), 60)
    print(f"  ✓ Total run time: {minutes}m {seconds}s")


if __name__ == "__main__":
    main()
