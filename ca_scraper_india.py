from playwright.sync_api import sync_playwright
import time, csv, re, urllib.parse, os, platform, random
from datetime import datetime

# =====================================================================
#  CHARTERED ACCOUNTANT SCRAPER - ALL INDIA, END TO END
#  28 states + 8 union territories -> 732 districts -> 19,300 PIN codes
#  Google Maps -> CSV (with / without website) -> Excel report
#
#  Why PIN codes and not "every street":
#    Google Maps shows max ~120 results per search, so one search per
#    street is impossible (India has millions). A PIN code is the
#    finest grid that covers every locality / road in the country:
#    19,300 PINs x up to 120 results each reaches every CA office.
#
#  Phase 1: every district x 5 keywords        (~3,660 searches)
#  Phase 2: every PIN code x PIN_KEYWORDS       (~19,300 searches)
#
#  Run:   pip install playwright openpyxl
#         python -m playwright install chromium
#         python ca_scraper_india.py
#
#  Only some states:   set STATES=Karnataka,Tamil Nadu   (PowerShell: $env:STATES="Karnataka")
#  Only districts:     set CA_MODE=districts   (or pincodes / both = default)
#
#  Safe to stop anytime (Ctrl+C). Run again and it resumes.
#  Needs india_pincodes.csv next to this script (India Post directory).
# =====================================================================

# ================= CONFIG =================

IS_WINDOWS = platform.system() == "Windows"
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

if IS_WINDOWS:
    CHROME_PATH = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
    USER_DATA_DIR = r"C:\Users\ADMI\chrome_playwright_profile"
else:
    CHROME_PATH = os.environ.get("CHROME_PATH", "")
    USER_DATA_DIR = os.environ.get("USER_DATA_DIR", os.path.join(os.getcwd(), "chrome_profile"))

HEADLESS = os.environ.get("HEADLESS", "0" if IS_WINDOWS else "1") == "1"
MAX_RUNTIME_MINUTES = int(os.environ.get("MAX_RUNTIME_MINUTES", "0"))     # 0 = no limit
EXCEL_EVERY = int(os.environ.get("EXCEL_EVERY", "200"))                    # 0 = only at the end
CAPTCHA_COOLDOWN_MIN = int(os.environ.get("CAPTCHA_COOLDOWN_MIN", "30"))
SHARD_TOTAL = int(os.environ.get("SHARD_TOTAL", "1"))
SHARD_INDEX = int(os.environ.get("SHARD_INDEX", "0"))
CA_MODE = os.environ.get("CA_MODE", "both").lower()                        # districts | pincodes | both
STATES_FILTER = {s.strip().lower() for s in os.environ.get("STATES", "").split(",") if s.strip()}

PINCODE_FILE = os.environ.get("PINCODE_FILE", os.path.join(SCRIPT_DIR, "india_pincodes.csv"))

USER_AGENT = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
              "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")

# District-level searches: several keywords, because a district has far more
# than 120 CA offices and each keyword surfaces a different slice.
DISTRICT_KEYWORDS = [
    "chartered accountant",
    "CA firm",
    "tax consultant",
    "GST consultant",
    "audit firm",
]

# PIN-level searches: one keyword is enough per PIN (small area).
# Add "tax consultant" here for a deeper (2x longer) run.
PIN_KEYWORDS = [
    "chartered accountant",
]

MAX_SCROLLS = 35
CLICK_LIMIT = 120
PANEL_WAIT_SECONDS = 6       # raise to 8-10 on a slow connection

OUTPUT_WITH_WEBSITE = "ca_india_with_website.csv"
OUTPUT_NO_WEBSITE = "ca_india_no_website.csv"
OUTPUT_EXCEL = "ca_india_FINAL.xlsx"
DONE_FILE = "ca_india_done_searches.txt"

if SHARD_TOTAL > 1:
    _sfx = f"_shard{SHARD_INDEX}"
    OUTPUT_WITH_WEBSITE = f"ca_india_with_website{_sfx}.csv"
    OUTPUT_NO_WEBSITE = f"ca_india_no_website{_sfx}.csv"
    OUTPUT_EXCEL = f"ca_india{_sfx}.xlsx"
    DONE_FILE = f"ca_india_done_searches{_sfx}.txt"

# Keep only results that look like CA / tax / accounting businesses
FILTER_CA_ONLY = True
CA_WORDS = [
    "chartered", "accountant", "accounting", "accounts", "audit", "auditor", "tax", "gst",
    "consultant", "consultancy", "finance", "financial", "bookkeeping", "company secretary",
    "itr", "income tax", "ca ", "& co", "and co", "associates", "advisor", "advisory",
]

CSV_HEADER = ["Company", "Category", "Phone", "Rating", "Reviews", "Website", "Address",
              "PIN", "District", "State", "Keyword", "Search Area", "Maps URL", "Timestamp"]

# ================= LOCATIONS (all India) =================

def load_locations():
    """Returns {state: {district: [(pin, locality), ...]}} from the India Post directory."""
    if not os.path.exists(PINCODE_FILE):
        raise SystemExit(f"Missing {PINCODE_FILE} - keep india_pincodes.csv next to this script.")
    tree = {}
    with open(PINCODE_FILE, encoding="utf-8") as f:
        for r in csv.DictReader(f):
            state, district = r["State"], r["District"]
            if STATES_FILTER and state.lower() not in STATES_FILTER:
                continue
            tree.setdefault(state, {}).setdefault(district, []).append((r["Pincode"], r["Locality"]))
    return tree

def build_jobs(tree):
    """Each job = (query, keyword, search_area, district, state)."""
    jobs = []
    if CA_MODE in ("districts", "both"):
        for state, districts in tree.items():
            for district in districts:
                area = f"{district}, {state}"
                for kw in DISTRICT_KEYWORDS:
                    jobs.append((f"{kw} in {area}", kw, area, district, state))
    if CA_MODE in ("pincodes", "both"):
        for state, districts in tree.items():
            for district, pins in districts.items():
                for pin, locality in pins:
                    area = f"{locality} {pin}, {district}"
                    for kw in PIN_KEYWORDS:
                        jobs.append((f"{kw} in {area}", kw, area, district, state))
    return jobs

# ================= HELPERS =================

def clean_phone(text):
    if not text:
        return ""
    cleaned = re.sub(r"[^\d+]", "", text)
    return cleaned if len(re.sub(r"\D", "", cleaned)) >= 10 else ""

def create_writer(file):
    exists = os.path.exists(file) and os.path.getsize(file) > 0
    f = open(file, "a", newline="", encoding="utf-8")
    w = csv.writer(f)
    if not exists:
        w.writerow(CSV_HEADER)
    return f, w

def load_done():
    if not os.path.exists(DONE_FILE):
        return set()
    with open(DONE_FILE, encoding="utf-8") as f:
        return {l.strip() for l in f if l.strip()}

def mark_done(query):
    with open(DONE_FILE, "a", encoding="utf-8") as f:
        f.write(query + "\n")

def place_id_from_href(href):
    if not href:
        return ""
    m = re.search(r"!1s(0x[0-9a-f]+:0x[0-9a-f]+)", href)
    if m:
        return m.group(1)
    m = re.search(r"/place/([^/]+)/", href)
    return m.group(1) if m else ""

def make_key(name, phone):
    digits = re.sub(r"\D", "", phone or "")[-10:]
    return f"{(name or '').strip().lower()}|{digits}"

def norm(s):
    return re.sub(r"\s+", " ", (s or "")).strip().lower()

def looks_like_ca(category, name):
    if not FILTER_CA_ONLY:
        return True
    text = f" {category} {name} ".lower()
    return any(w in text for w in CA_WORDS) or re.search(r"\bca\b", text) is not None

def pin_from_address(address):
    m = re.search(r"\b(\d{6})\b", address or "")
    return m.group(1) if m else ""

def safe_text(page, selector):
    try:
        loc = page.locator(selector).first
        if loc.count() > 0:
            return loc.inner_text().strip()
    except Exception:
        pass
    return ""

def card_fallback(card):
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
    try:
        if "/sorry/" in page.url:
            return True
        if page.locator('iframe[src*="recaptcha"]').count() > 0:
            return True
    except Exception:
        pass
    return False

def read_panel(page):
    address = re.sub(r"^[^\w]+", "", safe_text(page, 'button[data-item-id="address"]')).strip()
    phone = ""
    try:
        btn = page.locator('button[data-item-id*="phone"]').first
        if btn.count() > 0:
            phone = clean_phone((btn.get_attribute("data-item-id") or "").replace("phone:tel:", "")) \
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
    reviews = ""
    try:
        rv = page.locator('div.F7nice span[aria-label*="review"]').first
        if rv.count() > 0:
            reviews = re.sub(r"\D", "", rv.get_attribute("aria-label") or "")
    except Exception:
        pass
    return {
        "address": address, "phone": phone, "website": website, "reviews": reviews,
        "rating": safe_text(page, 'div.F7nice span[aria-hidden="true"]'),
        "category": safe_text(page, "button.DkEaL"),
    }

# ================= EXCEL =================

def build_excel():
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill
    except ImportError:
        print("openpyxl not installed -> pip install openpyxl  (CSVs are still saved)")
        return

    def read_rows(file):
        if not os.path.exists(file):
            return []
        with open(file, encoding="utf-8") as f:
            return list(csv.reader(f))[1:]

    with_rows, no_rows = read_rows(OUTPUT_WITH_WEBSITE), read_rows(OUTPUT_NO_WEBSITE)
    wb = Workbook()
    hf, hfill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F3A5F")
    widths = [38, 24, 16, 8, 10, 40, 55, 9, 20, 22, 22, 40, 50, 20]

    def add_sheet(ws, title, rows):
        ws.title = title
        ws.append(CSV_HEADER)
        for c in ws[1]:
            c.font, c.fill = hf, hfill
        for r in rows:
            ws.append(r + [""] * (len(CSV_HEADER) - len(r)))
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for i, w in enumerate(widths):
            ws.column_dimensions[chr(65 + i)].width = w

    add_sheet(wb.active, "No Website (hot leads)", no_rows)
    add_sheet(wb.create_sheet(), "With Website", with_rows)

    ws = wb.create_sheet("Summary by State")
    ws.append(["State", "Districts", "No Website", "With Website", "Total"])
    for c in ws[1]:
        c.font, c.fill = hf, hfill
    si, di = CSV_HEADER.index("State"), CSV_HEADER.index("District")
    counts, dists = {}, {}
    for rows, col in ((no_rows, 0), (with_rows, 1)):
        for r in rows:
            st = r[si] if len(r) > si and r[si] else "Unknown"
            counts.setdefault(st, [0, 0])[col] += 1
            dists.setdefault(st, set()).add(r[di] if len(r) > di else "")
    for st, (n, w) in sorted(counts.items(), key=lambda x: -sum(x[1])):
        ws.append([st, len(dists.get(st, ())), n, w, n + w])
    ws.append(["TOTAL", "", len(no_rows), len(with_rows), len(no_rows) + len(with_rows)])
    ws[ws.max_row][0].font = Font(bold=True)
    for col, w in zip("ABCDE", (40, 10, 14, 14, 10)):
        ws.column_dimensions[col].width = w

    wb.save(OUTPUT_EXCEL)
    print(f"Excel report saved: {OUTPUT_EXCEL}")

# ================= SETUP =================

TREE = load_locations()
ALL_JOBS = build_jobs(TREE)
if SHARD_TOTAL > 1:
    ALL_JOBS = ALL_JOBS[SHARD_INDEX::SHARD_TOTAL]    # round-robin = equal work per runner
    print(f"Shard {SHARD_INDEX + 1}/{SHARD_TOTAL}")

with_file, with_writer = create_writer(OUTPUT_WITH_WEBSITE)
no_file, no_writer = create_writer(OUTPUT_NO_WEBSITE)

seen, seen_ids = set(), set()
for _f in (OUTPUT_WITH_WEBSITE, OUTPUT_NO_WEBSITE):
    if os.path.exists(_f):
        with open(_f, encoding="utf-8") as _fh:
            for _r in csv.DictReader(_fh):
                seen.add(make_key(_r.get("Company", ""), _r.get("Phone", "")))
                _pid = place_id_from_href(_r.get("Maps URL", ""))
                if _pid:
                    seen_ids.add(_pid)

done = load_done()
remaining = sum(1 for j in ALL_JOBS if j[0] not in done)
n_districts = sum(len(d) for d in TREE.values())
n_pins = sum(len(p) for d in TREE.values() for p in d.values())
print(f"States/UTs: {len(TREE)} | Districts: {n_districts} | PIN codes: {n_pins} | Mode: {CA_MODE}")
print(f"Searches total: {len(ALL_JOBS)} | done: {len(ALL_JOBS) - remaining} | remaining: {remaining}")
print(f"CAs already saved earlier: {len(seen)}")

saved_count = 0
done_this_run = 0
run_start = time.time()

# ================= SCRAPER =================

try:
    with sync_playwright() as p:
        launch_kwargs = dict(
            user_data_dir=USER_DATA_DIR,
            headless=HEADLESS,
            args=["--start-maximized", "--no-sandbox", "--disable-dev-shm-usage",
                  "--disable-blink-features=AutomationControlled"],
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

        for idx, (query, keyword, area, district, state) in enumerate(ALL_JOBS):
            if query in done:
                continue

            if MAX_RUNTIME_MINUTES and (time.time() - run_start) / 60 >= MAX_RUNTIME_MINUTES:
                print(f"\nReached MAX_RUNTIME_MINUTES={MAX_RUNTIME_MINUTES} - stopping cleanly.")
                break

            eta = ""
            if done_this_run:
                left = len(ALL_JOBS) - len(done)
                eta = f" | ETA ~{(time.time() - run_start) / done_this_run * left / 3600:.1f} hrs"
            print(f"\n[{idx+1}/{len(ALL_JOBS)}] {query} ({state}){eta}")

            url = "https://www.google.com/maps/search/" + urllib.parse.quote_plus(query)
            try:
                page.goto(url, timeout=45000)
                page.wait_for_load_state("domcontentloaded")
            except Exception:
                print("Page load failed - will retry next run")
                continue
            time.sleep(3)
            handle_consent(page)

            if is_blocked(page):
                print(f"⚠️ Google captcha / unusual traffic - sleeping {CAPTCHA_COOLDOWN_MIN} min")
                time.sleep(CAPTCHA_COOLDOWN_MIN * 60)
                continue

            search_saved = 0

            def save(name, info, href):
                global saved_count
                if not name:
                    return 0
                key = make_key(name, info["phone"])
                pid = place_id_from_href(href)
                if key in seen or (pid and pid in seen_ids):
                    return 0
                if not looks_like_ca(info["category"], name):
                    return 0
                if not info["phone"] and not info["website"]:
                    return 0
                seen.add(key)
                if pid:
                    seen_ids.add(pid)
                row = [name, info["category"], info["phone"], info["rating"], info["reviews"],
                       info["website"], info["address"], pin_from_address(info["address"]),
                       district, state, keyword, area, href or page.url,
                       datetime.now().strftime("%Y-%m-%d %H:%M:%S")]
                if info["website"]:
                    with_writer.writerow(row); with_file.flush()
                    print(f"🌐 {name[:40]} | {district}")
                else:
                    no_writer.writerow(row); no_file.flush()
                    print(f"📵 {name[:40]} | {district}")
                saved_count += 1
                return 1

            # ---------- results list (or a single place page) ----------
            try:
                page.wait_for_selector('div[role="feed"]', timeout=15000)
            except Exception:
                if page.locator("h1.DUwDvf").count() > 0:
                    search_saved += save(safe_text(page, "h1.DUwDvf"), read_panel(page), page.url)
                else:
                    print("No results")
                mark_done(query); done.add(query); done_this_run += 1
                continue

            last_count, stable = 0, 0
            for _ in range(MAX_SCROLLS):
                try:
                    page.evaluate("""() => { const f = document.querySelector('div[role="feed"]');
                                             if (f) f.scrollBy(0, f.scrollHeight); }""")
                except Exception:
                    break
                time.sleep(0.8)
                if page.locator("span.HlvSq").count() > 0:      # end of list
                    break
                current = page.locator("div.Nv2PK").count()
                stable = stable + 1 if current == last_count else 0
                last_count = current
                if stable >= 4:
                    break

            cards = page.locator("div.Nv2PK")
            count = cards.count()
            print("Businesses found:", count)

            for i in range(min(count, CLICK_LIMIT)):
                try:
                    card = cards.nth(i)
                    card.scroll_into_view_if_needed(timeout=3000)
                    link = card.locator("a.hfpxzc").first
                    card_name = (link.get_attribute("aria-label") or "").strip() if link.count() > 0 else ""
                    href = (link.get_attribute("href") or "") if link.count() > 0 else ""

                    # Already saved from another district / PIN -> don't even click
                    pid = place_id_from_href(href)
                    if pid and pid in seen_ids:
                        continue

                    name = ""
                    for _attempt in range(2):
                        try:
                            link.click(timeout=3000)
                        except Exception:
                            try:
                                card.click(timeout=3000)
                            except Exception:
                                h = card.element_handle()
                                if h:
                                    page.evaluate("(el) => el.click()", h)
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

                    try:
                        page.wait_for_selector('button[data-item-id="address"], button[data-item-id*="phone"], '
                                               'a[data-item-id="authority"]', timeout=2500)
                    except Exception:
                        pass
                    time.sleep(0.3)

                    if name:
                        info = read_panel(page)
                    else:
                        name = card_name          # panel never loaded -> use list card only
                        info = {"address": "", "phone": "", "website": "", "reviews": "",
                                "rating": "", "category": ""}
                    fb = card_fallback(card)
                    for k in ("phone", "website", "rating", "category"):
                        info[k] = info[k] or fb[k]

                    search_saved += save(name, info, href)
                except Exception:
                    continue

            print(f"✅ {query}: {search_saved} new | saved this run: {saved_count} | total on file: {len(seen)}")
            mark_done(query); done.add(query); done_this_run += 1

            if EXCEL_EVERY and done_this_run % EXCEL_EVERY == 0:
                try:
                    build_excel()
                except Exception as e:
                    print("Excel build skipped:", e)

            time.sleep(random.uniform(2, 5))

        context.close()

except KeyboardInterrupt:
    print("\nStopped by user - progress saved. Run again to resume.")

with_file.close()
no_file.close()
build_excel()

finished = sum(1 for j in ALL_JOBS if j[0] in done)
print("\n" + "=" * 50)
print("SCRAPING COMPLETE" if finished >= len(ALL_JOBS) else "SCRAPING PAUSED")
print("=" * 50)
print(f"Searches done: {finished}/{len(ALL_JOBS)}")
print(f"CAs saved this run: {saved_count} | total on file: {len(seen)}")
print(f"With websites:    {OUTPUT_WITH_WEBSITE}")
print(f"Without websites: {OUTPUT_NO_WEBSITE}")
print(f"Excel report:     {OUTPUT_EXCEL}")
print("=" * 50)
