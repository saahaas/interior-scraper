import csv, glob, re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

# Combines all CA shard CSVs into ONE deduped Excel file: ca_india_FINAL.xlsx

OUTPUT_EXCEL = "ca_india_FINAL.xlsx"
HEADERS = ["Company", "Category", "Phone", "Rating", "Reviews", "Website", "Address",
           "PIN", "District", "State", "Keyword", "Search Area", "Maps URL", "Timestamp"]
WIDTHS = [38, 24, 16, 8, 10, 40, 55, 9, 20, 22, 22, 40, 50, 20]


def key(r):
    m = re.search(r"!1s(0x[0-9a-f]+:0x[0-9a-f]+)", r.get("Maps URL", "") or "")
    if m:
        return m.group(1)
    digits = re.sub(r"\D", "", r.get("Phone", "") or "")[-10:]
    return f"{(r.get('Company') or '').strip().lower()}|{digits}"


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
with_rows = load("ca_india_with_website*.csv", seen)
no_rows = load("ca_india_no_website*.csv", seen)

wb = Workbook()
hf, hfill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F3A5F")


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


sheet(wb.active, "No Website (hot leads)", no_rows)
sheet(wb.create_sheet(), "With Website", with_rows)

ws = wb.create_sheet("Summary by State")
ws.append(["State", "Districts", "No Website", "With Website", "Total"])
for c in ws[1]:
    c.font, c.fill = hf, hfill
si, di = HEADERS.index("State"), HEADERS.index("District")
counts, dists = {}, {}
for rows, col in ((no_rows, 0), (with_rows, 1)):
    for r in rows:
        st = r[si] or "Unknown"
        counts.setdefault(st, [0, 0])[col] += 1
        dists.setdefault(st, set()).add(r[di])
for st, (n, w) in sorted(counts.items(), key=lambda x: -sum(x[1])):
    ws.append([st, len(dists[st]), n, w, n + w])
ws.append(["TOTAL", "", len(no_rows), len(with_rows), len(no_rows) + len(with_rows)])

done = 0
for f in glob.glob("ca_india_done_searches*.txt"):
    with open(f, encoding="utf-8") as fh:
        done += sum(1 for l in fh if l.strip())
ws.append([])
ws.append(["Searches done", done])
for col, w in zip("ABCDE", (40, 10, 14, 14, 10)):
    ws.column_dimensions[col].width = w

wb.save(OUTPUT_EXCEL)
print(f"Saved {OUTPUT_EXCEL}: {len(no_rows)} no-website + {len(with_rows)} with website")
