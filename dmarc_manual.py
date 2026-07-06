import re
import subprocess
import sys
import os
from datetime import datetime

# ── Auto-install dependencies ─────────────────────────────────────────────────
for pkg in ["dnspython", "openpyxl"]:
    try:
        __import__(pkg.replace("python", ""))
    except ImportError:
        subprocess.run([sys.executable, "-m", "pip", "install", "-q", pkg])

import dns.resolver
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ═══════════════════════════════════════════════════════════════════════════════
# PASTE YOUR RAW DATA HERE — paste one city/batch at a time, then run the script.
# Run again with the next city's data pasted in — results accumulate into the
# same Excel file (named after BUSINESS_TYPE) instead of overwriting it.
# ═══════════════════════════════════════════════════════════════════════════════
DOMAINS = """



"""

# Type the city and business type for THIS batch. Both are optional — leave
# either as "" and the script will just leave that column blank. No auto-
# detection happens anymore; whatever you type here is used for every domain
# found in this paste.
#
# Stray leading/trailing spaces in BUSINESS_TYPE are ignored automatically
# (e.g. "Accounting " and "Accounting" always map to the same file), so a
# typo with extra whitespace won't accidentally create a second spreadsheet.
CITY = ""
BUSINESS_TYPE = " "
# ═══════════════════════════════════════════════════════════════════════════════

# ── Constants ─────────────────────────────────────────────────────────────────
MANAGED = ("dmarcian", "valimail", "agari", "proofpoint", "mimecast", "easydmarc",
           "ondmarc", "redsift", "powerdmarc", "fraudmarc", "uriports", "skysnag")
DOMAIN_RE = re.compile(r"([a-z0-9-]+\.)+[a-z]{2,}", re.I)
FREE = {"gmail.com", "yahoo.com", "aol.com", "hotmail.com", "outlook.com", "icloud.com",
        "protonmail.com", "zoho.com", "yandex.com", "mail.com"}

# Phone number pattern: matches +1 416-322-5000, (416) 322-5000, 416.322.5000, etc.
PHONE_RE = re.compile(
    r"(?:\+?\d{1,3}[\s.-]?)?(?:\(\d{2,4}\)[\s.-]?)?\d{3,4}[\s.-]?\d{3,4}[\s.-]?\d{0,4}"
)

# ── Grade → row colour (only EXPOSED/WEAK get a row colour) ───────────────────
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
    s = re.sub(r"^[a-z]+://", "", raw.strip().strip("\"'"), flags=re.I)
    m = DOMAIN_RE.search(s)
    if not m:
        return None
    d = re.sub(r"^www\.", "", m.group(0).lower().split("/")[0].split(":")[0])
    if "@" in raw:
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


# ── DMARC checker ────────────────────────────────────────────────────────────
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


# ── Extract entries (domain + phone) from one raw paste ───────────────────────
# Category and city are no longer auto-detected from the text — they're taken
# straight from the CITY / BUSINESS_TYPE variables above and applied to every
# domain found in this batch.
def extract_entries(text: str) -> list:
    seen, result = set(), []
    lines = [l.strip() for l in text.splitlines()]
    pending_phone = None

    for line in lines:
        if not line:
            continue

        # Phone number line → remember it for the next domain we find
        if is_phone_line(line):
            pending_phone = extract_phone(line)
            continue

        # Skip other obvious noise lines
        if re.match(r"^\d+(\.\d+)?\s*(stars?|Reviews?|\(\d+\))", line, re.I):
            continue
        if re.match(r"^\d+\s+\w+", line) and any(tok in line for tok in ("St", "Ave", "Rd", "Blvd")):
            continue  # street address
        if line.lower() in ("open", "closed") or line.lower().startswith(("closes", "opens")):
            continue  # hours noise

        d = normalize(line)
        if d and d not in seen:
            seen.add(d)
            result.append({
                "domain": d,
                "phone": pending_phone or "",
            })
            pending_phone = None  # consumed

    return result


# ── City-grouped storage ───────────────────────────────────────────────────────
# Instead of one flat list of rows, the workbook is rebuilt from an ordered
# list of city "groups": [{"city": "Toronto", "updated": "...", "rows": [...]}]
# New cities are appended as a new group at the bottom. Re-running the same
# city adds/updates rows inside its existing group (in place) and refreshes
# that group's "Last Updated" stamp — it does not create a duplicate header.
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
            continue  # blank spacer row
        col_a = row[0]
        col_b = row[1] if len(row) > 1 else None

        # A city header row has text in column A (e.g. "Toronto — Last Updated: ...")
        # and nothing that looks like a domain in column B.
        if isinstance(col_a, str) and col_a.strip() and not (isinstance(col_b, str) and "." in (col_b or "")):
            city_name = col_a.split("—")[0].strip()
            current = {"city": city_name, "updated": "", "rows": []}
            groups.append(current)
            continue

        # Otherwise treat it as a data row: #, Domain, Phone, Category, City, Grade, Notes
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
    """Adds/updates new_rows (already-checked dicts) into the group matching
    `city`. Appends a new group at the end if this city hasn't been seen yet.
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

    all_rows = [r for g in groups for r in g["rows"]]
    cities_seen = [g["city"] for g in groups if g.get("city")]

    # ── Info banner: industry / cities / run date ─────────────────────────────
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
    counter = 0

    for g_idx, g in enumerate(groups):
        # Blank spacer row before every group except the very first one
        if g_idx > 0:
            excel_row += 1
            ws.row_dimensions[excel_row].height = 8

        # City header row
        excel_row += 1
        city_label = g["city"] or "(No city specified)"
        header_text = f"{city_label}   —   Last Updated: {g.get('updated') or datetime.now().strftime('%Y-%m-%d %H:%M')}   —   {len(g['rows'])} companies"
        ws.merge_cells(start_row=excel_row, start_column=1, end_row=excel_row, end_column=7)
        ch_cell = ws.cell(row=excel_row, column=1, value=header_text)
        ch_cell.fill = PatternFill("solid", fgColor=CITY_HEADER_FILL)
        ch_cell.font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
        ch_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[excel_row].height = 22

        for r in g["rows"]:
            counter += 1
            excel_row += 1
            grade = r["grade"]
            colours = COLOURS.get(grade, {"bg": None, "fg": "000000"})

            if colours["bg"]:
                row_fill = PatternFill("solid", fgColor=colours["bg"])
            else:
                row_fill = PatternFill("solid", fgColor="F5F5F5" if counter % 2 == 0 else "FFFFFF")

            row_data = [counter, r["domain"], r["phone"], r.get("category", ""), r.get("city", ""), grade, r["note"]]
            for col, val in enumerate(row_data, 1):
                cell = ws.cell(row=excel_row, column=col, value=val)
                cell.fill = row_fill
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

    # ── Summary sheet ────────────────────────────────────────────────────────
    ws2 = wb.create_sheet("Summary")

    ws2.merge_cells("A1:B1")
    summary_banner = ws2["A1"]
    summary_banner.value = banner_text
    summary_banner.font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    summary_banner.fill = PatternFill("solid", fgColor="2E3A59")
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
        fill = PatternFill("solid", fgColor=colours["bg"]) if colours["bg"] else PatternFill("solid", fgColor="EEEEEE")
        font = Font(color=colours["fg"], bold=True, name="Arial")

        c1 = ws2.cell(row=i, column=1, value=grade)
        c2 = ws2.cell(row=i, column=2, value=count)
        for c in [c1, c2]:
            c.fill = fill
            c.font = font
            c.alignment = Alignment(horizontal="center")

    total = sum(counts.values())
    next_row = 4 + len(counts) + 1
    ws2.cell(row=next_row, column=1, value="Total Domains Checked").font = Font(bold=True, name="Arial")
    ws2.cell(row=next_row, column=2, value=total)
    ws2.cell(row=next_row + 1, column=1, value="Last Updated").font = Font(bold=True, name="Arial")
    ws2.cell(row=next_row + 1, column=2, value=datetime.now().strftime("%Y-%m-%d %H:%M"))

    # Per-city breakdown, if multiple cities have accumulated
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
        print(f"\n❌  Couldn't save to: {path}")
        print("   This file is probably open in Excel right now (Windows locks it while it's open),")
        print("   or it's marked read-only / mid-sync in OneDrive.")
        print("   Close the file (and check it isn't read-only) and run the script again.")
        sys.exit(1)


def filename_for_category(category: str) -> str:
    # Trim stray whitespace so e.g. "Accounting " and "Accounting" are
    # treated as the exact same business type and map to the same file.
    category = (category or "").strip()
    if not category:
        return "Company_Results.xlsx"
    safe = re.sub(r"[^A-Za-z0-9]+", "_", category).strip("_")
    safe = "_".join(w.capitalize() for w in safe.split("_"))
    return f"{safe}_Results.xlsx"


# ── Main ──────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    business_type = (BUSINESS_TYPE or "").strip()
    city = (CITY or "").strip()

    print("Extracting domains and phone numbers...")
    entries = extract_entries(DOMAINS)
    print(f"Found {len(entries)} domain(s) to check in this batch.\n")

    out_path = os.path.join(
        os.path.dirname(os.path.abspath(__file__)), filename_for_category(business_type)
    )

    # ── Load anything already saved for this industry (as city groups) ───────
    groups = load_existing_groups(out_path)
    existing_total = sum(len(g["rows"]) for g in groups)
    print(f"Loaded {existing_total} existing row(s) across {len(groups)} city group(s) "
          f"from {os.path.basename(out_path)} (if any).\n")

    checked_rows = [check(e["domain"], e["phone"], business_type, city) for e in entries]
    new_count, updated_count, unchanged_count = merge_into_groups(groups, city, business_type, checked_rows)

    build_excel(groups, out_path, category=business_type)

    total_rows = sum(len(g["rows"]) for g in groups)
    print(f"\n✅  Excel saved → {out_path}")
    print(f"   New: {new_count}   Updated: {updated_count}   Unchanged: {unchanged_count}   "
          f"Total in file: {total_rows} across {len(groups)} city group(s)")
