import csv, glob, re, json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

# Combines all shard CSVs (and any old laptop CSVs) into ONE deduped Excel file.

OUTPUT_EXCEL = "bathsalt_leads_FINAL.xlsx"
HEADERS = ["Company", "Category", "Phone", "Rating", "Reviews", "Website", "Address",
           "Keyword", "Area", "Type", "Maps URL", "Timestamp"]


def place_id(href):
    m = re.search(r"!1s(0x[0-9a-f]+:0x[0-9a-f]+)", href or "")
    return m.group(1) if m else ""


def key(r):
    pid = place_id(r.get("Maps URL", ""))
    if pid:
        return pid
    return f"{(r.get('Company') or '').strip().lower()}|{(r.get('Address') or '').strip().lower()[:40]}"


def load(pattern, seen):
    rows = []
    for file in sorted(glob.glob(pattern)):
        with open(file, encoding="utf-8") as f:
            for r in csv.DictReader(f):
                k = key(r)
                if k in seen:
                    continue
                seen.add(k)
                rows.append([r.get(h, "") for h in HEADERS])
    return rows


seen = set()
with_rows = load("bathsalt_leads_with_website*.csv", seen)
no_rows = load("bathsalt_leads_no_website*.csv", seen)
nc_rows = load("bathsalt_leads_no_contact*.csv", seen)

wb = Workbook()
hf, hfill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F3A5F")
WIDTHS = [38, 24, 16, 8, 10, 40, 50, 24, 30, 10, 50, 20]


def sheet(ws, title, rows):
    ws.title = title
    ws.append(HEADERS)
    for c in ws[1]:
        c.font, c.fill = hf, hfill
    for r in rows:
        ws.append(r)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for i, w in enumerate(WIDTHS):
        ws.column_dimensions[chr(65 + i)].width = w


sheet(wb.active, "Phone - No Website", no_rows)
sheet(wb.create_sheet(), "With Website", with_rows)
sheet(wb.create_sheet(), "No Contact", nc_rows)

# Summary by area type + category
ws = wb.create_sheet("Summary")
ws.append(["Group", "Phone - No Website", "With Website", "No Contact", "Total"])
for c in ws[1]:
    c.font, c.fill = hf, hfill
counts = {}
area_idx, type_idx = HEADERS.index("Area"), HEADERS.index("Type")
for rows, col in ((no_rows, 0), (with_rows, 1), (nc_rows, 2)):
    for r in rows:
        city = "Mysuru" if "mysore" in (r[area_idx] or "").lower() or "mysuru" in (r[area_idx] or "").lower() else "Bengaluru"
        g = f"{city} - {r[type_idx] or 'area'}"
        counts.setdefault(g, [0, 0, 0])[col] += 1
for g, v in sorted(counts.items()):
    ws.append([g, *v, sum(v)])
ws.append(["TOTAL", len(no_rows), len(with_rows), len(nc_rows), len(no_rows) + len(with_rows) + len(nc_rows)])

done = 0
for f in glob.glob("bathsalt_progress*.json"):
    try:
        with open(f, encoding="utf-8") as fh:
            done += len(json.load(fh))
    except Exception:
        pass
ws.append([])
ws.append(["Searches done", done])
for col, w in zip("ABCDE", (24, 20, 14, 12, 10)):
    ws.column_dimensions[col].width = w

wb.save(OUTPUT_EXCEL)
print(f"Saved {OUTPUT_EXCEL}: {len(no_rows)} phone-only + {len(with_rows)} with website + {len(nc_rows)} no contact")