import re
import subprocess
import sys
import os
import time
import asyncio
from datetime import datetime

# ── Auto-install dependencies ─────────────────────────────────────────────────
for pkg in ["dnspython", "openpyxl", "playwright"]:
    try:
        if pkg == "playwright":
            import playwright
        else:
            __import__(pkg.replace("python", ""))
    except ImportError:
        subprocess.run([sys.executable, "-m", "pip", "install", "-q", pkg], check=True)

import dns.resolver
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ═══════════════════════════════════════════════════════════════════════════════
#  AUTO-SCRAPER CONFIGURATION
# ═══════════════════════════════════════════════════════════════════════════════
BUSINESS_TYPE = "Real Estate"   # Google Maps search term (e.g. "Real Estate", "Law Firms")

# Output file name — leave blank to use BUSINESS_TYPE as the file name.
# e.g. set FILE_NAME = "Real Estate 2" to save as Real_Estate_2_Results.xlsx
# while still searching Google Maps for "Real Estate <city>"
FILE_NAME     = ""              

CITIES = """
Columbus
Cleveland
Phoenix
Tucson
New York
Chicago
"""

# ── Scraper Settings ──────────────────────────────────────────────────────────
HEADLESS      = True    # True = browser runs silently in the background
SCROLL_PAUSE  = 1.2     # seconds between sidebar scrolls
MAX_NO_CHANGE = 5       # stop scrolling after this many consecutive non-changing scrolls
WORKERS       = 12      # parallel browser tabs per city (detail page visits)
CITY_WORKERS  = 6       # cities scraped concurrently (number of browser instances)
# ═══════════════════════════════════════════════════════════════════════════════

# ── Constants ─────────────────────────────────────────────────────────────────
MANAGED = ("dmarcian", "valimail", "agari", "proofpoint", "mimecast", "easydmarc",
           "ondmarc", "redsift", "powerdmarc", "fraudmarc", "uriports", "skysnag")
DOMAIN_RE = re.compile(r"([a-z0-9-]+\.)+[a-z]{2,}", re.I)
FREE = {"gmail.com", "yahoo.com", "aol.com", "hotmail.com", "outlook.com", "icloud.com",
        "protonmail.com", "zoho.com", "yandex.com", "mail.com"}

PHONE_RE = re.compile(
    r"(?:\+?\d{1,3}[\s.-]?)?(?:\(\d{2,4}\)[\s.-]?)?\d{3,4}[\s.-]?\d{3,4}[\s.-]?\d{0,4}"
)

COLOURS = {
    "EXPOSED":   {"bg": "FF4444", "fg": "CC0000"},
    "WEAK":      {"bg": "FFE066", "fg": "B8860B"},
    "PARTIAL":   {"bg": None,     "fg": "000000"},
    "PROTECTED": {"bg": None,     "fg": "000000"},
    "MANAGED":   {"bg": None,     "fg": "000000"},
}
ORDER = {"EXPOSED": 0, "WEAK": 1, "PARTIAL": 2, "MANAGED": 3, "PROTECTED": 4}

CITY_HEADER_FILL = "2E3A59"


# ── Domain normaliser ─────────────────────────────────────────────────────────
def normalize(raw: str):
    s = re.sub(r"^[a-z]+://", "", (raw or "").strip().strip("\"'"), flags=re.I)
    m = DOMAIN_RE.search(s)
    if not m:
        return None
    d = re.sub(r"^www\.", "", m.group(0).lower().split("/")[0].split(":")[0])
    if "@" in (raw or ""):
        d = raw.strip().split("@")[-1].strip().lower()
        m2 = DOMAIN_RE.match(d)
        d = m2.group(0) if m2 else d
    return None if d in FREE else d


# ── Phone extractor ───────────────────────────────────────────────────────────
def is_phone_line(line: str) -> bool:
    digits = re.sub(r"\D", "", line)
    return bool(re.match(r"^\+?\d[\d\s().-]{6,}$", line)) and 7 <= len(digits) <= 15


def extract_phone(line: str):
    m = PHONE_RE.search(line)
    return m.group(0).strip() if m else None


# ── DNS TXT lookup ────────────────────────────────────────────────────────────
def txt_records(name: str):
    try:
        return [b"".join(r.strings).decode(errors="replace")
                for r in dns.resolver.resolve(name, "TXT", lifetime=6)]
    except Exception:
        return []


# ── DMARC checker ─────────────────────────────────────────────────────────────
def check(domain: str, phone: str, category: str, city: str) -> dict:
    dmarc = next((t for t in txt_records("_dmarc." + domain)
                  if t.lower().startswith("v=dmarc1")), None)
    pol, rua = None, ""
    if dmarc:
        for part in dmarc.split(";"):
            part = part.strip()
            if part.lower().startswith("p="):
                pol = part.split("=", 1)[1].strip().lower()
            if part.lower().startswith("rua="):
                rua = part.split("=", 1)[1].lower()

    if not dmarc:
        g, n = "EXPOSED",   "No DMARC record. Anyone can spoof this domain."
    elif pol in (None, "none"):
        g, n = "WEAK",      "p=none — DMARC installed but not enforcing."
    elif pol == "quarantine":
        g, n = "PARTIAL",   "p=quarantine — emails go to spam, not blocked."
    elif pol == "reject":
        g, n = "PROTECTED", "p=reject — fully protected."
    else:
        g, n = "WEAK",      f"Unknown policy '{pol}'."

    if any(vendor in rua for vendor in MANAGED):
        g, n = "MANAGED", n + " Already managed by a DMARC vendor."

    return {
        "domain": domain, "phone": phone or "", "category": category or "",
        "city": city or "", "grade": g, "note": n,
    }


# ── Extract entries (domain + phone) from raw text ────────────────────────────
def extract_entries(text: str) -> list:
    seen, result = set(), []
    lines = [l.strip() for l in text.splitlines()]
    pending_phone = None

    for line in lines:
        if not line:
            continue
        if is_phone_line(line):
            pending_phone = extract_phone(line)
            continue
        if re.match(r"^\d+(\.\d+)?\s*(stars?|Reviews?|\(\d+\))", line, re.I):
            continue
        if re.match(r"^\d+\s+\w+", line) and any(tok in line for tok in ("St", "Ave", "Rd", "Blvd")):
            continue
        if line.lower() in ("open", "closed") or line.lower().startswith(("closes", "opens")):
            continue

        d = normalize(line)
        if d and d not in seen:
            seen.add(d)
            result.append({"domain": d, "phone": pending_phone or ""})
            pending_phone = None

    return result


# ═══════════════════════════════════════════════════════════════════════════════
#  GOOGLE MAPS SCRAPER
# ═══════════════════════════════════════════════════════════════════════════════

def _ensure_playwright_browsers():
    """Install Chromium browser binaries if not already present."""
    try:
        result = subprocess.run(
            [sys.executable, "-m", "playwright", "install", "chromium"],
            capture_output=True, text=True
        )
        if result.returncode != 0:
            print(f"  [WARN] playwright install: {result.stderr[:200]}")
    except Exception as e:
        print(f"  [WARN] Could not install playwright browsers: {e}")


# ── Low-level async helpers ────────────────────────────────────────────────────

async def _fetch_one(tab_sem: asyncio.Semaphore, context, url: str) -> dict:
    """
    Open ONE place-detail URL in its own tab, pull website + phone, close tab.
    Runs up to WORKERS of these concurrently per city via tab_sem.
    """
    async with tab_sem:
        page = await context.new_page()
        try:
            await page.goto(url, wait_until="domcontentloaded", timeout=20000)
            # Smart wait: up to 3 s for the info panel — skips unnecessary sleep
            try:
                await page.wait_for_selector('[data-item-id]', timeout=3000)
            except Exception:
                pass

            domain    = None
            phone_num = None

            # ── Website ───────────────────────────────────────────────────
            for sel in [
                'a[data-item-id="authority"]',
                'a[aria-label*="website" i]',
                'button[data-item-id="authority"]',
            ]:
                el = await page.query_selector(sel)
                if el:
                    href = await el.get_attribute("href") or await el.get_attribute("data-url") or ""
                    domain = normalize(href)
                    if domain:
                        break

            # Fallback: first external link anywhere on the panel
            if not domain:
                for el in await page.query_selector_all(
                    'a[href^="http"]:not([href*="google"]):not([href*="goo.gl"])'
                ):
                    d = normalize(await el.get_attribute("href") or "")
                    if d:
                        domain = d
                        break

            # ── Phone ─────────────────────────────────────────────────────
            for sel in [
                '[data-item-id^="phone:tel"]',
                'button[data-item-id^="phone"]',
                '[aria-label*="phone" i]',
            ]:
                el = await page.query_selector(sel)
                if el:
                    raw = await el.get_attribute("aria-label") or await el.inner_text() or ""
                    m = PHONE_RE.search(raw)
                    if m:
                        phone_num = m.group(0).strip()
                        break

            return {"domain": domain, "phone": phone_num or ""}

        except Exception:
            return {"domain": None, "phone": ""}
        finally:
            await page.close()


async def _scrape_city(city_sem: asyncio.Semaphore, pw, city: str, business_type: str,
                       print_lock: asyncio.Lock) -> tuple:
    """
    Full pipeline for ONE city (runs concurrently with other cities).
    Returns (city_name, [{"domain": ..., "phone": ...}, ...])
    """
    async with city_sem:
        query = f"{business_type} {city}"
        url   = f"https://www.google.com/maps/search/{query.replace(' ', '+')}"

        async with print_lock:
            print(f"\n  [{city}] Searching Google Maps: \"{query}\"")

        # Each city gets its own isolated browser context
        browser = await pw.chromium.launch(
            headless=HEADLESS,
            args=["--disable-blink-features=AutomationControlled",
                  "--no-sandbox", "--disable-dev-shm-usage"]
        )
        context = await browser.new_context(
            viewport={"width": 1400, "height": 900},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/125.0.0.0 Safari/537.36"
            ),
            locale="en-US",
        )

        place_urls = []

        try:
            # ── Phase 1: scroll sidebar, collect all place URLs ───────────
            list_page = await context.new_page()
            try:
                await list_page.goto(url, wait_until="domcontentloaded", timeout=30000)
                try:
                    await list_page.wait_for_selector('[role="feed"]', timeout=15000)
                except Exception:
                    async with print_lock:
                        print(f"  [{city}] WARN: No sidebar feed — skipping.")
                    return city, []

                prev_count = 0
                no_change  = 0
                scroll_num = 0

                while True:
                    scroll_num += 1
                    cards     = await list_page.query_selector_all('[role="feed"] > div')
                    cur_count = len(cards)

                    if cur_count == prev_count:
                        no_change += 1
                        if no_change >= MAX_NO_CHANGE:
                            async with print_lock:
                                print(f"  [{city}] Phase 1 done: {cur_count} items after {scroll_num} scrolls.")
                            break
                    else:
                        no_change  = 0
                        prev_count = cur_count

                    await list_page.eval_on_selector(
                        '[role="feed"]', "el => el.scrollTo(0, el.scrollHeight)"
                    )
                    await asyncio.sleep(SCROLL_PAUSE)

                    try:
                        end = await list_page.query_selector("text=\"You've reached the end of the list.\"")
                        if end:
                            async with print_lock:
                                print(f"  [{city}] End of list reached after {scroll_num} scrolls.")
                            break
                    except Exception:
                        pass

                # Harvest unique place URLs
                seen_urls = set()
                for card in await list_page.query_selector_all('[role="feed"] > div'):
                    link = await card.query_selector('a[href*="/maps/place"]')
                    if link:
                        href = await link.get_attribute("href")
                        if href and href not in seen_urls:
                            seen_urls.add(href)
                            place_urls.append(href)

                async with print_lock:
                    print(f"  [{city}] {len(place_urls)} URLs — starting Phase 2 "
                          f"({WORKERS} parallel tabs)...")
            finally:
                await list_page.close()

            # ── Phase 2: parallel tab visits ──────────────────────────────
            tab_sem = asyncio.Semaphore(WORKERS)
            raw     = await asyncio.gather(
                *[_fetch_one(tab_sem, context, u) for u in place_urls]
            )

            # Deduplicate and log
            results      = []
            seen_domains = set()
            for r in raw:
                if r and r.get("domain") and r["domain"] not in seen_domains:
                    seen_domains.add(r["domain"])
                    results.append(r)

            async with print_lock:
                print(f"  [{city}] Done — {len(results)} unique domains found.")

            return city, results

        finally:
            await browser.close()


async def _scrape_all(cities: list, business_type: str) -> dict:
    """
    Entry-point coroutine: runs all cities with up to CITY_WORKERS concurrently.
    Returns { city_name: [{"domain": ..., "phone": ...}, ...] }
    """
    from playwright.async_api import async_playwright

    city_sem   = asyncio.Semaphore(CITY_WORKERS)
    print_lock = asyncio.Lock()

    async with async_playwright() as pw:
        tasks = [
            _scrape_city(city_sem, pw, city.strip(), business_type, print_lock)
            for city in cities if city.strip()
        ]
        results = await asyncio.gather(*tasks, return_exceptions=True)

    city_data = {}
    for item in results:
        if isinstance(item, Exception):
            print(f"  ERROR in city task: {item}")
        else:
            city_name, entries = item
            city_data[city_name] = entries

    return city_data


def scrape_all_cities(cities: list, business_type: str) -> dict:
    """
    Public sync entry point — runs the entire async scraping pipeline and
    returns { city_name: [{"domain": ..., "phone": ...}, ...] }.
    """
    _ensure_playwright_browsers()
    return asyncio.run(_scrape_all(cities, business_type))


# ── City-grouped storage ───────────────────────────────────────────────────────
def load_existing_groups(path: str) -> list:
    """Returns an ordered list of city groups parsed back out of the sheet,
    or [] if the file doesn't exist / can't be read."""
    if not os.path.exists(path):
        return []
    try:
        wb = load_workbook(path)
        ws = wb["DMARC Results"]
    except Exception:
        return []

    groups = []
    current = None
    for row in ws.iter_rows(min_row=4, values_only=True):
        if not row or all(v in (None, "") for v in row):
            continue
        col_a = row[0]
        col_b = row[1] if len(row) > 1 else None

        if isinstance(col_a, str) and col_a.strip() and not (isinstance(col_b, str) and "." in (col_b or "")):
            city_name = col_a.split("—")[0].strip()
            current = {"city": city_name, "updated": "", "rows": []}
            groups.append(current)
            continue

        if current is None:
            current = {"city": "", "updated": "", "rows": []}
            groups.append(current)
        _, domain, phone, category, city, grade, note = (row + (None,) * 7)[:7]
        if domain:
            current["rows"].append({
                "domain": domain, "phone": phone or "", "category": category or "",
                "city": city or current["city"], "grade": grade or "", "note": note or "",
            })
    return groups


def merge_into_groups(groups: list, city: str, category: str, new_rows: list):
    """Adds/updates new_rows into the group matching `city`.
    Returns (new_count, updated_count, unchanged_count)."""
    city_key = (city or "").strip().lower()
    target = None
    for g in groups:
        if (g["city"] or "").strip().lower() == city_key:
            target = g
            break

    if target is None:
        target = {"city": city, "updated": "", "rows": []}
        groups.append(target)

    by_domain = {r["domain"]: r for r in target["rows"]}
    new_count, updated_count, unchanged_count = 0, 0, 0

    for r in new_rows:
        if r["domain"] not in by_domain:
            target["rows"].append(r)
            by_domain[r["domain"]] = r
            new_count += 1
            print(f"  [NEW]      [{r['grade']:<9}]  {r['domain']}")
        else:
            old = by_domain[r["domain"]]
            if old.get("grade") != r["grade"]:
                idx = target["rows"].index(old)
                target["rows"][idx] = r
                by_domain[r["domain"]] = r
                updated_count += 1
                print(f"  [UPDATED]  [{old.get('grade','?'):<9}] -> [{r['grade']:<9}]  {r['domain']}")
            else:
                unchanged_count += 1
                print(f"  [SAME]     [{r['grade']:<9}]  {r['domain']}")

    target["rows"].sort(key=lambda r: ORDER.get(r["grade"], 9))
    target["updated"] = datetime.now().strftime("%Y-%m-%d %H:%M")
    return new_count, updated_count, unchanged_count


# ── Build colour-coded Excel workbook (city-grouped layout) ──────────────────
def build_excel(groups: list, path: str, category: str = ""):
    wb = Workbook()
    ws = wb.active
    ws.title = "DMARC Results"

    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    header_fill = PatternFill("solid", fgColor="1A1A2E")
    header_font = Font(bold=True, color="FFFFFF", name="Arial", size=11)

    all_rows    = [r for g in groups for r in g["rows"]]
    cities_seen = [g["city"] for g in groups if g.get("city")]

    # ── Info banner ───────────────────────────────────────────────────────
    info_bits = []
    if category:
        info_bits.append(f"Industry: {category}")
    if cities_seen:
        info_bits.append(f"Cities: {', '.join(cities_seen)}")
    info_bits.append(f"Last Updated: {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    info_bits.append(f"Total Companies: {len(all_rows)}")
    banner_text = "   |   ".join(info_bits)

    ws.merge_cells("A1:G1")
    banner_cell = ws["A1"]
    banner_cell.value = banner_text
    banner_cell.font = Font(bold=True, color="FFFFFF", name="Arial", size=12)
    banner_cell.fill = PatternFill("solid", fgColor="2E3A59")
    banner_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26

    table_header_row = 3
    headers = ["#", "Domain", "Phone", "Category", "City", "DMARC Grade", "Notes"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=table_header_row, column=col, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws.row_dimensions[table_header_row].height = 22

    excel_row = table_header_row
    counter   = 0

    for g_idx, g in enumerate(groups):
        if g_idx > 0:
            excel_row += 1
            ws.row_dimensions[excel_row].height = 8

        excel_row += 1
        city_label  = g["city"] or "(No city specified)"
        header_text = (
            f"{city_label}   \u2014   Last Updated: "
            f"{g.get('updated') or datetime.now().strftime('%Y-%m-%d %H:%M')}"
            f"   \u2014   {len(g['rows'])} companies"
        )
        ws.merge_cells(start_row=excel_row, start_column=1, end_row=excel_row, end_column=7)
        ch_cell = ws.cell(row=excel_row, column=1, value=header_text)
        ch_cell.fill = PatternFill("solid", fgColor=CITY_HEADER_FILL)
        ch_cell.font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
        ch_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[excel_row].height = 22

        for r in g["rows"]:
            counter   += 1
            excel_row += 1
            grade      = r["grade"]
            colours    = COLOURS.get(grade, {"bg": None, "fg": "000000"})

            if colours["bg"]:
                row_fill = PatternFill("solid", fgColor=colours["bg"])
            else:
                row_fill = PatternFill("solid", fgColor="F5F5F5" if counter % 2 == 0 else "FFFFFF")

            row_data = [counter, r["domain"], r["phone"], r.get("category", ""),
                        r.get("city", ""), grade, r["note"]]
            for col, val in enumerate(row_data, 1):
                cell = ws.cell(row=excel_row, column=col, value=val)
                cell.fill   = row_fill
                cell.border = border
                cell.alignment = Alignment(vertical="center", wrap_text=(col == 7))
                if col == 6:
                    cell.font = Font(name="Arial", size=10, bold=True, color=colours["fg"])
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif col == 1:
                    cell.font = Font(name="Arial", size=10, color="888888")
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif col in (3, 4, 5):
                    cell.font = Font(name="Arial", size=10, color="000000")
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.font = Font(name="Arial", size=10, color="000000")
            ws.row_dimensions[excel_row].height = 18

    col_widths = [5, 32, 18, 22, 16, 14, 55]
    for col, width in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = width

    # ── Summary sheet ─────────────────────────────────────────────────────
    ws2 = wb.create_sheet("Summary")

    ws2.merge_cells("A1:B1")
    summary_banner = ws2["A1"]
    summary_banner.value = banner_text
    summary_banner.font  = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    summary_banner.fill  = PatternFill("solid", fgColor="2E3A59")
    summary_banner.alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[1].height = 24

    counts = {}
    for r in all_rows:
        counts[r["grade"]] = counts.get(r["grade"], 0) + 1

    ws2["A3"], ws2["B3"] = "Grade", "Count"
    for cell in [ws2["A3"], ws2["B3"]]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for i, (grade, count) in enumerate(
        sorted(counts.items(), key=lambda x: ORDER.get(x[0], 9)), start=4
    ):
        colours = COLOURS.get(grade, {"bg": None, "fg": "000000"})
        fill    = PatternFill("solid", fgColor=colours["bg"]) if colours["bg"] else PatternFill("solid", fgColor="EEEEEE")
        font    = Font(color=colours["fg"], bold=True, name="Arial")
        c1 = ws2.cell(row=i, column=1, value=grade)
        c2 = ws2.cell(row=i, column=2, value=count)
        for c in [c1, c2]:
            c.fill = fill
            c.font = font
            c.alignment = Alignment(horizontal="center")

    total    = sum(counts.values())
    next_row = 4 + len(counts) + 1
    ws2.cell(row=next_row,     column=1, value="Total Domains Checked").font = Font(bold=True, name="Arial")
    ws2.cell(row=next_row,     column=2, value=total)
    ws2.cell(row=next_row + 1, column=1, value="Last Updated").font = Font(bold=True, name="Arial")
    ws2.cell(row=next_row + 1, column=2, value=datetime.now().strftime("%Y-%m-%d %H:%M"))

    unique_cities = sorted(set(cities_seen))
    if len(unique_cities) > 1:
        city_row = next_row + 3
        ws2.cell(row=city_row, column=1, value="By City").font = Font(bold=True, name="Arial", size=11)
        city_row += 1
        ws2.cell(row=city_row, column=1, value="City").font = header_font
        ws2.cell(row=city_row, column=2, value="Count").font = header_font
        ws2.cell(row=city_row, column=1).fill = header_fill
        ws2.cell(row=city_row, column=2).fill = header_fill
        for c in unique_cities:
            city_row += 1
            count_c = sum(1 for r in all_rows if r.get("city") == c)
            ws2.cell(row=city_row, column=1, value=c)
            ws2.cell(row=city_row, column=2, value=count_c)

    ws2.column_dimensions["A"].width = 34
    ws2.column_dimensions["B"].width = 16

    try:
        wb.save(path)
    except PermissionError:
        print(f"\n  Couldn't save to: {path}")
        print("   The file is probably open in Excel right now.")
        print("   Close it and run the script again.")
        sys.exit(1)


def filename_for_category(category: str) -> str:
    category = (category or "").strip()
    if not category:
        return "Company_Results.xlsx"
    safe = re.sub(r"[^A-Za-z0-9]+", "_", category).strip("_")
    safe = "_".join(w.capitalize() for w in safe.split("_"))
    return f"{safe}_Results.xlsx"


# ── Main ───────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    business_type = (BUSINESS_TYPE or "").strip()
    file_label = (FILE_NAME or "").strip() or business_type
    out_path = os.path.join(
        os.path.dirname(os.path.abspath(__file__)),
        filename_for_category(file_label)
    )

    groups = load_existing_groups(out_path)
    existing_total = sum(len(g["rows"]) for g in groups)
    print(f"Loaded {existing_total} existing row(s) across {len(groups)} city group(s) "
          f"from {os.path.basename(out_path)} (if any).\n")

    # ── Auto-scrape mode ──────────────────────────────────────────────
    cities = [c.strip() for c in CITIES.strip().splitlines() if c.strip()]
    if not cities:
        print("No cities found in CITIES. Add at least one city name.")
        sys.exit(1)

    print(f"AUTO-SCRAPE MODE")
    print(f"   Business type : {business_type}")
    print(f"   Cities ({len(cities)}): {', '.join(cities)}")
    print(f"   Output file   : {out_path}\n")

    city_data = scrape_all_cities(cities, business_type)

    grand_new = grand_updated = grand_unchanged = 0
    for city, entries in city_data.items():
        if not entries:
            print(f"\n  {city}: No domains found — skipping.")
            continue

        print(f"\n  Checking DMARC for {city} ({len(entries)} domains)...")
        checked = [check(e["domain"], e["phone"], business_type, city) for e in entries]
        n, u, s = merge_into_groups(groups, city, business_type, checked)
        grand_new       += n
        grand_updated   += u
        grand_unchanged += s

        # Save after every city so partial progress is never lost
        build_excel(groups, out_path, category=business_type)
        print(f"   Saved after {city}  (New: {n}  Updated: {u}  Same: {s})")

    total_rows = sum(len(g["rows"]) for g in groups)
    print(f"\n{'='*60}")
    print(f"All done!  Excel -> {out_path}")
    print(f"   New: {grand_new}   Updated: {grand_updated}   Unchanged: {grand_unchanged}")
    print(f"   Total in file: {total_rows} across {len(groups)} city group(s)")
