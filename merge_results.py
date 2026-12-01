import csv, glob, os, re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

# Combines every shard CSV (and any old laptop CSVs) into ONE deduped Excel file.

OUTPUT_EXCEL = "interior_india_30k_FINAL.xlsx"
HEADER = ["Company", "Phone", "Rating", "Reviews", "Website", "Area", "Timestamp",
          "City", "Address", "Category", "Maps URL", "Keyword"]


def key(row):
    digits = re.sub(r"[^\d]", "", row.get("Phone", "") or "")[-10:]
    return f"{(row.get('Company', '') or '').strip().lower()}|{digits}"


def load(pattern, seen):
    rows = []
    for file in sorted(glob.glob(pattern)):
        with open(file, encoding="utf-8") as f:
            for r in csv.DictReader(f):
                k = key(r)
                if k in seen:
                    continue
                seen.add(k)
                rows.append([r.get(h, "") for h in HEADER])
    return rows


seen = set()
with_rows = load("interior_india_30k_with_website*.csv", seen)
no_rows = load("interior_india_30k_no_website*.csv", seen)

wb = Workbook()
hf, hfill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F3A5F")


def sheet(ws, title, rows):
    ws.title = title
    ws.append(HEADER)
    for c in ws[1]:
        c.font, c.fill = hf, hfill
    for r in rows:
        ws.append(r)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for i, w in enumerate([38, 16, 8, 10, 40, 30, 20, 16, 50, 26, 50, 30]):
        ws.column_dimensions[chr(65 + i)].width = w


sheet(wb.active, "No Website (hot leads)", no_rows)
sheet(wb.create_sheet(), "With Website", with_rows)

ws = wb.create_sheet("Summary by City")
ws.append(["City", "No Website", "With Website", "Total"])
for c in ws[1]:
    c.font, c.fill = hf, hfill
counts = {}
for rows, col in ((no_rows, 0), (with_rows, 1)):
    for r in rows:
        counts.setdefault(r[7] or "Unknown", [0, 0])[col] += 1
for city, (n, w) in sorted(counts.items(), key=lambda x: -sum(x[1])):
    ws.append([city, n, w, n + w])
ws.append(["TOTAL", len(no_rows), len(with_rows), len(no_rows) + len(with_rows)])

done = 0
for f in glob.glob("interior_india_30k_done_searches*.txt"):
    with open(f, encoding="utf-8") as fh:
        done += sum(1 for line in fh if line.strip())
ws.append([])
ws.append(["Searches done", done, "of", 30000])

wb.save(OUTPUT_EXCEL)
print(f"Saved {OUTPUT_EXCEL}: {len(no_rows)} no-website + {len(with_rows)} with-website leads")
