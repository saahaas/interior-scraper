from playwright.sync_api import sync_playwright
import time, csv, re, urllib.parse, os, json
from datetime import datetime

# =====================================================================
#  BATH SALT LEADS SCRAPER — Bengaluru + Mysuru (Google Maps)
#  Target: premium retailers, malls, gift / wellness / beauty / organic
#  stores, spas & salons that could stock or resell bath salts.
# =====================================================================

# ================= CONFIG =================

import platform, random

IS_WINDOWS = platform.system() == "Windows"

if IS_WINDOWS:
    CHROME_PATH = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
    USER_DATA_DIR = r"C:\Users\ADMI\chrome_playwright_profile"
else:
    # Linux server / GitHub Actions: Playwright's own Chromium
    CHROME_PATH = os.environ.get("CHROME_PATH", "")
    USER_DATA_DIR = os.environ.get("USER_DATA_DIR", os.path.join(os.getcwd(), "chrome_profile"))

HEADLESS = os.environ.get("HEADLESS", "0" if IS_WINDOWS else "1") == "1"
MAX_RUNTIME_MINUTES = int(os.environ.get("MAX_RUNTIME_MINUTES", "0"))   # 0 = no limit
CAPTCHA_COOLDOWN_MIN = int(os.environ.get("CAPTCHA_COOLDOWN_MIN", "30"))
SHARD_TOTAL = int(os.environ.get("SHARD_TOTAL", "1"))
SHARD_INDEX = int(os.environ.get("SHARD_INDEX", "0"))

USER_AGENT = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
              "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")

MAX_SCROLLS = 35
CLICK_LIMIT = 120

OUTPUT_WITH_WEBSITE = "bathsalt_leads_with_website.csv"
OUTPUT_NO_WEBSITE = "bathsalt_leads_no_website.csv"
OUTPUT_NO_CONTACT = "bathsalt_leads_no_contact.csv"   # no phone + no website (still useful: walk-in / Instagram leads)
SKIP_LOG = "bathsalt_skipped_log.csv"                 # every card that failed, with the reason
PANEL_WAIT_SECONDS = 6                                # raise to 8-10 if your internet is slow
PROGRESS_FILE = "bathsalt_progress.json"   # lets you stop & resume without repeating searches

# Parallel runners each write their own files (merged later by merge_bathsalt.py)
if SHARD_TOTAL > 1:
    _sfx = f"_shard{SHARD_INDEX}"
    OUTPUT_WITH_WEBSITE = f"bathsalt_leads_with_website{_sfx}.csv"
    OUTPUT_NO_WEBSITE = f"bathsalt_leads_no_website{_sfx}.csv"
    OUTPUT_NO_CONTACT = f"bathsalt_leads_no_contact{_sfx}.csv"
    SKIP_LOG = f"bathsalt_skipped_log{_sfx}.csv"
    PROGRESS_FILE = f"bathsalt_progress{_sfx}.json"

# ---------- KEYWORDS ----------
# PREMIUM keywords run on EVERY area/mall/street.
# EXTENDED keywords run only on premium hotspots (malls + high streets) to keep runtime sane.

PREMIUM_KEYWORDS = [
    "Bath and body store in",
    "Gift shop in",
    "Organic store in",
    "Spa in",
]

EXTENDED_KEYWORDS = [
    "Cosmetics store in",
    "Beauty products store in",
    "Wellness store in",
    "Ayurvedic products store in",
    "Luxury gift hamper store in",
    "Home decor and lifestyle store in",
    "Premium supermarket in",
    "Gourmet store in",
    "Aromatherapy store in",
    "Natural skincare store in",
    "Salon in",
    "Boutique hotel in",
    "Concept store in",
    "Perfume shop in",
]

# ---------- PREMIUM HOTSPOTS: MALLS + HIGH STREETS ----------

BENGALURU_HOTSPOTS = [
    # Malls
    "UB City Bangalore", "Phoenix Marketcity Whitefield", "Phoenix Mall of Asia Hebbal", "Orion Mall Rajajinagar",
    "Mantri Square Malleshwaram", "Forum Mall Koramangala", "Nexus Koramangala", "Garuda Mall Magrath Road",
    "VR Bengaluru Whitefield", "Inorbit Mall Whitefield", "Forum Shantiniketan Whitefield", "Lulu Mall Rajajinagar",
    "Orion Avenue Mall Banaswadi", "Orion Uptown Mall Old Madras Road", "Elements Mall Thanisandra",
    "Forum South Bengaluru Konanakunte", "Gopalan Arcade Mall RR Nagar", "Gopalan Signature Mall Old Madras Road",
    "Park Square Mall ITPL", "Royal Meenakshi Mall Bannerghatta Road", "Vega City Mall Bannerghatta Road",
    "Central Mall JP Nagar", "Nexus Shantiniketan Whitefield", "Brookefield Mall", "1 MG Lido Mall",
    "Bangalore Central Mall Bellandur", "Total Mall Sarjapur Road", "Commercial Street Bangalore",
    # High streets
    "Lavelle Road Bangalore", "Brigade Road Bangalore", "MG Road Bangalore", "Church Street Bangalore",
    "Vittal Mallya Road Bangalore", "Residency Road Bangalore", "Richmond Road Bangalore", "Cunningham Road Bangalore",
    "Kasturba Road Bangalore", "St Marks Road Bangalore", "Museum Road Bangalore", "Castle Street Bangalore",
    "100 Feet Road Indiranagar", "12th Main Indiranagar", "CMH Road Indiranagar", "80 Feet Road Koramangala",
    "Koramangala 5th Block", "Jayanagar 4th Block", "Sadashivanagar", "Dollars Colony", "Frazer Town",
    "Cooke Town", "Benson Town", "Richards Town", "Palace Road Bangalore", "Sankey Road Bangalore",
]

MYSURU_HOTSPOTS = [
    "Mall of Mysore", "Forum Centre City Mysore", "BM Habitat Mall Mysore", "Garuda Mall Mysore",
    "Devaraja Urs Road Mysore", "Sayyaji Rao Road Mysore", "Kalidasa Road Mysore", "Hunsur Road Mysore",
    "Ashoka Road Mysore", "Dhanvanthri Road Mysore", "Chamaraja Double Road Mysore",
]

# ---------- GENERAL AREAS (PREMIUM_KEYWORDS only) ----------

BENGALURU_AREAS = [
    "Banaswadi", "HBR Layout", "HRBR Layout", "Kammanahalli", "Lingarajapuram", "Vijayanagar", "HSR Layout", "BTM Layout",
    "Indiranagar", "Koramangala", "Jayanagar", "JP Nagar", "Banashankari", "Basavanagudi", "Malleshwaram", "Rajajinagar",
    "Electronic City", "Whitefield", "Marathahalli", "Yelahanka", "Hebbal", "Kengeri", "Peenya", "Jalahalli",
    "Kundalahalli", "Varthur", "Basaveshwaranagar", "Kamakshipalya", "Mahalakshmipuram Layout", "Nandini Layout",
    "Nagarabhavi", "RR Nagar", "Kumbalgodu", "Hennur", "Baiyyappanahalli", "KR Puram", "Mahadevapura",
    "Doddanekkundi", "Bhattarahalli", "Devanahalli", "Bagalur", "Kothanur", "Jakkur", "Sahakara Nagar", "RT Nagar",
    "Vidyaranyapura", "Hulimavu", "Bannerghatta Road", "Arekere", "Gottigere", "Bilekahalli", "Sarjapur Road",
    "Sarjapur", "Bellandur", "Kadubeesanahalli", "Horamavu", "Ramamurthy Nagar", "CV Raman Nagar", "HAL 2nd Stage",
    "Domlur", "Ejipura", "Ulsoor", "Shivajinagar", "Ashok Nagar", "Langford Town", "Shanthala Nagar", "Vasanth Nagar",
    "Seshadripuram", "Sanjay Nagar", "Dollars Colony", "Yeshwanthpur", "Mathikere", "Thanisandra", "Hennur Main Road",
    "Kalyan Nagar", "Hoodi", "ITPL Main Road", "Brookefield", "AECS Layout", "Haralur Road", "Kasavanahalli",
    "Begur", "Bommanahalli", "Hosur Road", "Uttarahalli", "Padmanabhanagar", "Kanakapura Road", "Talaghattapura",
    "Chandra Layout", "Vijayanagar Bangalore", "Malleswaram 8th Cross", "Sampige Road", "Rajajinagar 1st Block",
]

MYSURU_AREAS = [
    "Mysuru", "Mysore City", "Jayanagar Mysore", "Kuvempunagar Mysore", "Vijayanagar Mysore",
    "Saraswathipuram Mysore", "Gokulam Mysore", "Vontikoppal Mysore", "Yadavgiri Mysore", "Lakshmipuram Mysore",
    "Shivrampete Mysore", "Chamundipuram Mysore", "Nazarbad Mysore", "Bannimantap Mysore", "Metagalli Mysore",
    "Hebbal Mysore", "Belagola Mysore", "Srirampura Mysore", "JP Nagar Mysore", "Siddhartha Layout Mysore",
    "Ramakrishna Nagar Mysore", "Bogadi Mysore", "Hinkal Mysore", "Dattagalli Mysore", "Alanahalli Mysore",
]

# ================= BUILD QUERY LIST =================

def unique(seq):
    return list(dict.fromkeys(seq))

def build_queries():
    queries = []
    for spot in unique(BENGALURU_HOTSPOTS + MYSURU_HOTSPOTS):
        for kw in PREMIUM_KEYWORDS + EXTENDED_KEYWORDS:
            queries.append((kw, spot, "hotspot"))
    for area in unique(BENGALURU_AREAS):
        for kw in PREMIUM_KEYWORDS:
            queries.append((kw, f"{area} Bangalore", "area"))
    for area in unique(MYSURU_AREAS):
        for kw in PREMIUM_KEYWORDS:
            queries.append((kw, area, "area"))
    return queries

# ================= FUNCTIONS =================

def clean_phone(text):
    if not text:
        return ""
    cleaned = re.sub(r"[^\d+]", "", text)
    digits = re.sub(r"[^\d]", "", cleaned)
    if len(digits) >= 10:
        return cleaned
    return ""

HEADERS = ["Company", "Category", "Phone", "Rating", "Reviews", "Website", "Address",
           "Keyword", "Area", "Type", "Maps URL", "Timestamp"]

def create_writer(file):
    exists = os.path.exists(file)
    f = open(file, "a", newline="", encoding="utf-8")
    writer = csv.writer(f)
    if not exists or os.path.getsize(file) == 0:
        writer.writerow(HEADERS)
    return f, writer

def load_seen(*files):
    """Pre-load already-saved businesses so a resumed run doesn't duplicate rows."""
    seen = set()
    for file in files:
        if not os.path.exists(file):
            continue
        with open(file, encoding="utf-8") as f:
            for r in csv.DictReader(f):
                seen.add(make_key(r.get("Company", ""), r.get("Address", "")))
    return seen

def make_key(name, address):
    return f"{name.strip().lower()}|{address.strip().lower()[:40]}"

def load_progress():
    if os.path.exists(PROGRESS_FILE):
        try:
            with open(PROGRESS_FILE, encoding="utf-8") as f:
                return set(json.load(f))
        except Exception:
            pass
    return set()

def save_progress(done):
    with open(PROGRESS_FILE, "w", encoding="utf-8") as f:
        json.dump(sorted(done), f)

def place_id_from_href(href):
    """Unique Google place id from a Maps link, e.g. ...!1s0x3bae1670c9b44e6d:0xf8dfc3e8517e4fe0!..."""
    if not href:
        return ""
    m = re.search(r"!1s(0x[0-9a-f]+:0x[0-9a-f]+)", href)
    if m:
        return m.group(1)
    m = re.search(r"/place/([^/]+)/", href)
    return m.group(1) if m else href[:120]

def norm(s):
    return re.sub(r"\s+", " ", (s or "")).strip().lower()

def card_fallback(card):
    """Phone / website / rating straight from the list card (used when the side panel misses them)."""
    out = {"phone": "", "website": "", "rating": "", "category": ""}
    try:
        txt = card.inner_text()
        m = re.search(r"(\+?\d[\d \-]{8,}\d)", txt)
        if m:
            out["phone"] = clean_phone(m.group(1))
        m = re.search(r"\b([1-5]\.\d)\b", txt)
        if m:
            out["rating"] = m.group(1)
        lines = [l.strip() for l in txt.split("\n") if l.strip()]
        for l in lines[1:4]:
            part = l.split("·")[0].strip()
            if part and not re.search(r"\d", part) and len(part) < 40:
                out["category"] = part
                break
    except Exception:
        pass
    try:
        w = card.locator('a[data-value="Website"], a[aria-label*="website" i]').first
        if w.count() > 0:
            out["website"] = w.get_attribute("href") or ""
    except Exception:
        pass
    return out

def handle_consent(page):
    # Google cookie consent page (shows up on some server IPs)
    try:
        if "consent.google" in page.url:
            for label in ("Accept all", "Reject all", "I agree"):
                btn = page.locator(f'button:has-text("{label}")').first
                if btn.count() > 0:
                    btn.click(timeout=5000)
                    page.wait_for_load_state("domcontentloaded")
                    time.sleep(2)
                    return
    except Exception:
        pass

def is_blocked(page):
    # Google "unusual traffic" captcha page
    try:
        if "/sorry/" in page.url:
            return True
        if page.locator('iframe[src*="recaptcha"]').count() > 0:
            return True
    except Exception:
        pass
    return False

def safe_text(page, selector):
    try:
        loc = page.locator(selector).first
        if loc.count() > 0:
            return loc.inner_text().strip()
    except Exception:
        pass
    return ""

# ================= FILES =================

with_file, with_writer = create_writer(OUTPUT_WITH_WEBSITE)
no_file, no_writer = create_writer(OUTPUT_NO_WEBSITE)
nc_file, nc_writer = create_writer(OUTPUT_NO_CONTACT)

skip_exists = os.path.exists(SKIP_LOG) and os.path.getsize(SKIP_LOG) > 0
skip_file = open(SKIP_LOG, "a", newline="", encoding="utf-8")
skip_writer = csv.writer(skip_file)
if not skip_exists:
    skip_writer.writerow(["Card Name", "Reason", "Query", "Timestamp"])

def log_skip(card_name, reason, query):
    skip_writer.writerow([card_name, reason, query, datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    skip_file.flush()

seen = load_seen(OUTPUT_WITH_WEBSITE, OUTPUT_NO_WEBSITE, OUTPUT_NO_CONTACT)
seen_ids = set()
for _f in (OUTPUT_WITH_WEBSITE, OUTPUT_NO_WEBSITE, OUTPUT_NO_CONTACT):
    if os.path.exists(_f):
        with open(_f, encoding="utf-8") as _fh:
            for _r in csv.DictReader(_fh):
                _pid = place_id_from_href(_r.get("Maps URL", ""))
                if _pid:
                    seen_ids.add(_pid)
skipped_count = 0
done_queries = load_progress()
saved_count = 0

QUERIES = build_queries()

if SHARD_TOTAL > 1:
    QUERIES = QUERIES[SHARD_INDEX::SHARD_TOTAL]
    print(f"Shard {SHARD_INDEX + 1}/{SHARD_TOTAL}")

run_start = time.time()
print(f"Total searches planned: {len(QUERIES)} | already done: {len(done_queries)} | leads on file: {len(seen)}")

# ================= SCRAPER =================

with sync_playwright() as p:

    launch_kwargs = dict(
        user_data_dir=USER_DATA_DIR,
        headless=HEADLESS,
        args=[
            "--start-maximized",
            "--no-sandbox",
            "--disable-dev-shm-usage",
            "--disable-blink-features=AutomationControlled",
        ],
        viewport={"width": 1920, "height": 1080},
        locale="en-US",
        timezone_id="Asia/Kolkata",
        user_agent=USER_AGENT,
        extra_http_headers={"Accept-Language": "en-US,en;q=0.9"},
    )
    if CHROME_PATH and os.path.exists(CHROME_PATH):
        launch_kwargs["executable_path"] = CHROME_PATH

    context = p.chromium.launch_persistent_context(**launch_kwargs)

    page = context.new_page()

    try:
        for idx, (keyword, area, qtype) in enumerate(QUERIES):

            query = f"{keyword} {area}"
            if query in done_queries:
                continue

            if MAX_RUNTIME_MINUTES and (time.time() - run_start) / 60 >= MAX_RUNTIME_MINUTES:
                print(f"\nReached MAX_RUNTIME_MINUTES={MAX_RUNTIME_MINUTES} - stopping cleanly.")
                break

            print(f"\n[{idx+1}/{len(QUERIES)}] {query}")

            url = "https://www.google.com/maps/search/" + urllib.parse.quote_plus(query)

            try:
                page.goto(url, timeout=45000)
                page.wait_for_load_state("domcontentloaded")
            except Exception:
                print("Page load failed")
                continue

            time.sleep(3)

            handle_consent(page)

            if is_blocked(page):
                print(f"⚠️ Google captcha / unusual traffic - sleeping {CAPTCHA_COOLDOWN_MIN} min (search will be retried)")
                time.sleep(CAPTCHA_COOLDOWN_MIN * 60)
                continue

            # ================= WAIT FOR FEED =================

            try:
                page.wait_for_selector('div[role="feed"]', timeout=15000)
            except Exception:
                print("Feed not loaded (single result or no results)")
                done_queries.add(query)
                save_progress(done_queries)
                continue

            # ================= SCROLL (stops early at end of list) =================

            last_count, stable = 0, 0
            for _ in range(MAX_SCROLLS):
                try:
                    page.evaluate("""
                    () => {
                        const feed = document.querySelector('div[role="feed"]');
                        if (feed) feed.scrollBy(0, feed.scrollHeight);
                    }
                    """)
                except Exception:
                    break
                time.sleep(0.8)

                if page.locator("span.HlvSq").count() > 0:   # "You've reached the end of the list."
                    break
                current = page.locator("div.Nv2PK").count()
                stable = stable + 1 if current == last_count else 0
                last_count = current
                if stable >= 4:
                    break

            # ================= BUSINESS CARDS =================

            cards = page.locator("div.Nv2PK")
            count = cards.count()
            print("Businesses found:", count)

            for i in range(min(count, CLICK_LIMIT)):
                card_name = ""
                try:
                    card = cards.nth(i)
                    card.scroll_into_view_if_needed(timeout=3000)

                    link = card.locator("a.hfpxzc").first
                    card_name = (link.get_attribute("aria-label") or "").strip() if link.count() > 0 else ""
                    href = link.get_attribute("href") if link.count() > 0 else ""
                    pid = place_id_from_href(href)

                    # skip before clicking if we already have this exact place (saves time)
                    if pid and pid in seen_ids:
                        continue

                    # ---- click + wait until the side panel shows THIS card's business ----
                    name = ""
                    for attempt in range(2):
                        try:
                            link.click(timeout=3000)
                        except Exception:
                            try:
                                card.click(timeout=3000)
                            except Exception:
                                handle = card.element_handle()
                                if handle:
                                    page.evaluate("(el) => el.click()", handle)

                        deadline = time.time() + PANEL_WAIT_SECONDS
                        while time.time() < deadline:
                            name = safe_text(page, "h1.DUwDvf")
                            if name and (not card_name or norm(name) == norm(card_name)
                                         or norm(card_name).startswith(norm(name))
                                         or norm(name).startswith(norm(card_name))):
                                break
                            time.sleep(0.25)
                        else:
                            name = ""
                        if name:
                            break

                    if not name:
                        if card_name:
                            name = card_name   # panel never loaded — fall back to list card data
                        else:
                            skipped_count += 1
                            log_skip("", "panel did not load and card had no name", query)
                            continue

                    # let the contact rows render (they load a moment after the title)
                    try:
                        page.wait_for_selector('button[data-item-id="address"], button[data-item-id*="phone"], '
                                               'a[data-item-id="authority"]', timeout=2500)
                    except Exception:
                        pass
                    time.sleep(0.4)

                    # ================= DETAILS =================

                    address = safe_text(page, 'button[data-item-id="address"]')
                    address = re.sub(r"^[^\w]+", "", address).strip()

                    key = make_key(name, address)
                    if key in seen:
                        if pid:
                            seen_ids.add(pid)
                        continue

                    category = safe_text(page, "button.DkEaL")

                    phone = ""
                    try:
                        btn = page.locator('button[data-item-id*="phone"]').first
                        if btn.count() > 0:
                            phone = clean_phone(btn.get_attribute("data-item-id").replace("phone:tel:", "")) \
                                    or clean_phone(btn.inner_text())
                    except Exception:
                        pass

                    website = ""
                    try:
                        site = page.locator('a[data-item-id="authority"]').first
                        if site.count() > 0:
                            website = site.get_attribute("href") or ""
                    except Exception:
                        pass

                    rating = safe_text(page, 'div.F7nice span[aria-hidden="true"]')

                    reviews = ""
                    try:
                        rv = page.locator('div.F7nice span[aria-label*="review"]').first
                        if rv.count() > 0:
                            reviews = re.sub(r"[^\d]", "", rv.get_attribute("aria-label") or "")
                    except Exception:
                        pass

                    # ---- fill gaps from the list card ----
                    fb = card_fallback(card)
                    phone = phone or fb["phone"]
                    website = website or fb["website"]
                    rating = rating or fb["rating"]
                    category = category or fb["category"]

                    maps_url = href or page.url
                    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

                    seen.add(key)
                    if pid:
                        seen_ids.add(pid)

                    row = [name, category, phone, rating, reviews, website, address,
                           keyword.replace(" in", "").strip(), area, qtype, maps_url, timestamp]

                    if website:
                        with_writer.writerow(row)
                        with_file.flush()
                        print(f"🌐 {name[:40]} | {category[:20]} | {area}")
                    elif phone:
                        no_writer.writerow(row)
                        no_file.flush()
                        print(f"📵 {name[:40]} | {category[:20]} | {area}")
                    else:
                        nc_writer.writerow(row)
                        nc_file.flush()
                        print(f"❔ {name[:40]} | no phone/website | {area}")

                    saved_count += 1

                except Exception as e:
                    skipped_count += 1
                    log_skip(card_name, f"error: {str(e)[:120]}", query)
                    continue

            done_queries.add(query)
            save_progress(done_queries)
            print(f"Saved this run: {saved_count} | Skipped (see {SKIP_LOG}): {skipped_count} | Total unique leads: {len(seen)}")

            # Small random pause between searches
            time.sleep(random.uniform(2, 5))

    except KeyboardInterrupt:
        print("\nStopped by user — progress saved, re-run to resume.")

    finally:
        save_progress(done_queries)
        context.close()

with_file.close()
no_file.close()
nc_file.close()
skip_file.close()

print("\n" + "=" * 50)
print("SCRAPING COMPLETE")
print("=" * 50)
print(f"Businesses saved this run: {saved_count}")
print(f"Total unique leads on file: {len(seen)}")
print(f"With websites:    {OUTPUT_WITH_WEBSITE}")
print(f"Without websites: {OUTPUT_NO_WEBSITE}")
print(f"No contact:       {OUTPUT_NO_CONTACT}")
print(f"Skipped log:      {SKIP_LOG}  ({skipped_count} this run)")
print("=" * 50)