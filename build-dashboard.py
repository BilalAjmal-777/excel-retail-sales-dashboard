#!/usr/bin/env python3
"""Day 1 build: Advanced Excel Retail Sales Dashboard (foundation).

Generates a realistic retail sales dataset (Jan 2024 - Dec 2025), saves it
as CSV, and builds Retail-Sales-Dashboard.xlsx with openpyxl:
  Raw_Data   - the dataset as an Excel Table (includes 7 documented messy rows)
  Clean_Data - the cleaned dataset as an Excel Table
  Summary    - formula-driven tables (SUMIFS / COUNTIFS / LARGE / INDEX-MATCH)
  Dashboard  - 3 charts linked to the Summary tables

Day 1 of a 5-day build. This is the foundation, not the finished dashboard.
"""
import csv
import random
from datetime import date
from pathlib import Path

import openpyxl
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo

random.seed(42)

OUT = Path.home() / "workspace" / "portfolio" / "excel-retail-sales-dashboard"
OUT.mkdir(parents=True, exist_ok=True)

XLSX = OUT / "Retail-Sales-Dashboard.xlsx"
CSV_PATH = OUT / "Retail-Sales-Raw-Data.csv"

HEADERS = ["Date", "OrderID", "Region", "Category", "Product",
           "Quantity", "Unit Price", "Total Sales", "Payment Method", "Salesperson"]

REGIONS = ["Islamabad", "Rawalpindi", "Lahore", "Karachi"]
REGION_W = [0.22, 0.18, 0.32, 0.28]

STAFF = {
    "Islamabad": ["Ahmed Raza", "Sana Iqbal"],
    "Rawalpindi": ["Bilal Hussain", "Maryam Siddiqui"],
    "Lahore": ["Fatima Khan", "Usman Tariq", "Zainab Akhtar"],
    "Karachi": ["Ayesha Malik", "Hassan Ali", "Omar Farooq"],
}

# (product, price low, price high, qty min, qty max)
PRODUCTS = {
    "Electronics": [
        ("Smartphone", 45000, 120000, 1, 2),
        ("Laptop", 85000, 220000, 1, 1),
        ("LED TV", 55000, 150000, 1, 2),
        ("Air Conditioner", 90000, 180000, 1, 2),
        ("Refrigerator", 75000, 160000, 1, 1),
        ("Washing Machine", 55000, 110000, 1, 2),
    ],
    "Clothing": [
        ("Men's Shalwar Kameez", 3500, 8000, 1, 4),
        ("Women's Lawn Suit", 2800, 7500, 1, 5),
        ("Kids Wear", 1500, 4000, 1, 4),
        ("Winter Jacket", 6000, 15000, 1, 2),
        ("Formal Shirt", 2500, 6000, 1, 3),
    ],
    "Grocery": [
        ("Basmati Rice 5kg", 1200, 2500, 2, 12),
        ("Cooking Oil 5L", 2800, 4500, 1, 6),
        ("Sugar 5kg", 700, 1100, 2, 10),
        ("Tea 1kg", 1400, 2200, 1, 5),
        ("Flour 10kg", 1100, 1800, 2, 8),
        ("Spices Pack", 900, 2000, 1, 6),
    ],
    "Home": [
        ("Sofa Set", 85000, 180000, 1, 1),
        ("Dining Table", 45000, 95000, 1, 1),
        ("Bed Sheet Set", 3500, 9000, 1, 4),
        ("Curtains Pair", 4500, 12000, 1, 3),
        ("Floor Lamp", 6000, 15000, 1, 2),
        ("Dinner Set", 8000, 20000, 1, 2),
    ],
}

CATEGORIES = list(PRODUCTS.keys())
CAT_BASE_W = {"Electronics": 0.25, "Clothing": 0.30, "Grocery": 0.30, "Home": 0.15}

PAYMENTS = ["Cash", "Debit Card", "Credit Card", "JazzCash", "Easypaisa", "Bank Transfer"]
PAYMENT_W = [0.35, 0.25, 0.15, 0.12, 0.08, 0.05]

# Monthly volume multipliers (Ramadan/Eid spikes, 11.11 + winter sales, summer AC season)
MONTHS = [
    (2024, 1, 0.85), (2024, 2, 0.85), (2024, 3, 1.25), (2024, 4, 1.35),
    (2024, 5, 0.95), (2024, 6, 1.15), (2024, 7, 0.90), (2024, 8, 0.95),
    (2024, 9, 0.90), (2024, 10, 1.00), (2024, 11, 1.20), (2024, 12, 1.15),
    (2025, 1, 0.90), (2025, 2, 1.00), (2025, 3, 1.30), (2025, 4, 1.20),
    (2025, 5, 1.00), (2025, 6, 1.15), (2025, 7, 0.95), (2025, 8, 1.00),
    (2025, 9, 0.95), (2025, 10, 1.05), (2025, 11, 1.25), (2025, 12, 1.20),
]

# (year, month) -> {category: factor}
CAT_FACTOR = {}
for y, m in [(2024, 3), (2024, 4), (2025, 3)]:
    CAT_FACTOR[(y, m)] = {"Grocery": 1.30, "Clothing": 1.25}
for y in (2024, 2025):
    for m in (5, 6, 7, 8):
        CAT_FACTOR.setdefault((y, m), {})["Electronics"] = 1.20
for y, m in [(2024, 11), (2024, 12), (2025, 1), (2025, 11), (2025, 12)]:
    CAT_FACTOR.setdefault((y, m), {})["Clothing"] = 1.20
for y, m in [(2024, 11), (2024, 12), (2025, 11), (2025, 12)]:
    CAT_FACTOR.setdefault((y, m), {}).update({"Home": 1.10, "Electronics": 1.10})


def rand_day(year, month):
    if month == 12:
        last = date(year, 12, 31)
    else:
        last = date(year, month + 1, 1) - __import__("datetime").timedelta(days=1)
    first = date(year, month, 1)
    return first + __import__("datetime").timedelta(days=random.randint(0, (last - first).days))


def make_row(d):
    region = random.choices(REGIONS, weights=REGION_W)[0]
    factors = CAT_FACTOR.get((d.year, d.month), {})
    weights = [CAT_BASE_W[c] * factors.get(c, 1.0) for c in CATEGORIES]
    category = random.choices(CATEGORIES, weights=weights)[0]
    product, lo, hi, qmin, qmax = random.choice(PRODUCTS[category])
    qty = random.randint(qmin, qmax)
    price = round(random.randint(lo, hi) / 50) * 50
    return {
        "Date": d,
        "OrderID": "",
        "Region": region,
        "Category": category,
        "Product": product,
        "Quantity": qty,
        "Unit Price": price,
        "Total Sales": qty * price,
        "Payment Method": random.choices(PAYMENTS, weights=PAYMENT_W)[0],
        "Salesperson": random.choice(STAFF[region]),
    }


def row_to_list(r):
    return [r["Date"], r["OrderID"], r["Region"], r["Category"], r["Product"],
            r["Quantity"], r["Unit Price"], r["Total Sales"],
            r["Payment Method"], r["Salesperson"]]


# ---------------------------------------------------------------- dataset
TOTAL_BASE = 4000
total_w = sum(w for _, _, w in MONTHS)
counts = [round(TOTAL_BASE * w / total_w) for _, _, w in MONTHS]
counts[-1] += TOTAL_BASE - sum(counts)  # fix rounding so total is exactly 4000

base_rows = []
for (year, month, _), n in zip(MONTHS, counts):
    for _ in range(n):
        base_rows.append(make_row(rand_day(year, month)))

base_rows.sort(key=lambda r: r["Date"])
for i, r in enumerate(base_rows, start=1):
    r["OrderID"] = f"ORD-{r['Date'].year}-{i:05d}"

# ------------------------------------------------------------- messy rows
# 3 blank-quantity rows, 2 exact duplicates, 2 wrong-format dates.
messy = []
for i in range(3):
    r = make_row(rand_day(2025, random.choice([2, 6, 9])))
    r["OrderID"] = f"ORD-2025-{4001 + i:05d}"
    r["Quantity"] = None
    r["Total Sales"] = None
    messy.append(r)
for src in (base_rows[499], base_rows[1499]):
    messy.append(dict(src))  # exact duplicate, same OrderID
for j, (dstr, y, m) in enumerate([("15-03-2024", 2024, 3), ("March 22, 2025", 2025, 3)]):
    r = make_row(rand_day(y, m))
    r["OrderID"] = f"ORD-2025-{4004 + j:05d}"
    r["Date"] = dstr  # text, wrong format - Power Query will fix this
    messy.append(r)

raw_rows = base_rows + messy
MESSY_INFO = [
    ("ORD-2025-04001", "Raw_Data row 4002", "Quantity blank, Total Sales blank"),
    ("ORD-2025-04002", "Raw_Data row 4003", "Quantity blank, Total Sales blank"),
    ("ORD-2025-04003", "Raw_Data row 4004", "Quantity blank, Total Sales blank"),
    (base_rows[499]["OrderID"], "Raw_Data row 4005", "Exact duplicate of an earlier row"),
    (base_rows[1499]["OrderID"], "Raw_Data row 4006", "Exact duplicate of an earlier row"),
    ("ORD-2025-04004", "Raw_Data row 4007", "Date stored as text '15-03-2024' (dd-mm-yyyy)"),
    ("ORD-2025-04005", "Raw_Data row 4008", "Date stored as text 'March 22, 2025'"),
]

# Cleaned data: drop blank-quantity rows, drop duplicate copies, fix text dates.
clean_rows = []
seen_ids = set()
for r in raw_rows:
    if r["Quantity"] is None:
        continue
    if r["OrderID"] in seen_ids:
        continue
    seen_ids.add(r["OrderID"])
    r2 = dict(r)
    if isinstance(r2["Date"], str):
        if r2["Date"] == "15-03-2024":
            r2["Date"] = date(2024, 3, 15)
        else:
            r2["Date"] = date(2025, 3, 22)
    clean_rows.append(r2)
clean_rows.sort(key=lambda r: r["Date"])

print(f"Raw rows: {len(raw_rows)} (base {len(base_rows)} + messy {len(messy)})")
print(f"Clean rows: {len(clean_rows)}")
print(f"Total sales (clean): PKR {sum(r['Total Sales'] for r in clean_rows):,}")

# ------------------------------------------------------------------- CSV
with open(CSV_PATH, "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(HEADERS)
    for r in raw_rows:
        row = row_to_list(r)
        row[0] = r["Date"].isoformat() if hasattr(r["Date"], "isoformat") else r["Date"]
        w.writerow(row)
print(f"CSV written: {CSV_PATH}")

# -------------------------------------------------------------- workbook
wb = openpyxl.Workbook()
wb.properties.creator = "Bilal Ajmal"
wb.properties.title = "Retail Sales Dashboard - Advanced Excel Project"
wb.properties.description = "Day 1 foundation: retail sales dataset, cleaning, summary formulas, dashboard charts."

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(bold=True, size=14, color="1F4E78")
SECTION_FONT = Font(bold=True, size=12, color="1F4E78")
MONEY_FMT = '#,##0'
PCT_FMT = '0.0%'
DATE_FMT = 'DD-MMM-YYYY'

WIDTHS = {"A": 13, "B": 15, "C": 12, "D": 12, "E": 24,
          "F": 10, "G": 13, "H": 14, "I": 14, "J": 16}


def setup_data_sheet(ws, rows, table_name, style_name):
    ws.append(HEADERS)
    for r in rows:
        ws.append(row_to_list(r))
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        row[0].number_format = DATE_FMT
        row[5].number_format = '0'
        row[6].number_format = MONEY_FMT
        row[7].number_format = MONEY_FMT
    for col, w in WIDTHS.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    tab = Table(displayName=table_name, ref=f"A1:J{ws.max_row}")
    tab.tableStyleInfo = TableStyleInfo(name=style_name, showRowStripes=True)
    ws.add_table(tab)
    return ws


ws_raw = wb.active
ws_raw.title = "Raw_Data"
setup_data_sheet(ws_raw, raw_rows, "RawData", "TableStyleMedium9")

ws_clean = wb.create_sheet("Clean_Data")
setup_data_sheet(ws_clean, clean_rows, "CleanData", "TableStyleMedium2")

# -------------------------------------------------------------- Summary
ws = wb.create_sheet("Summary")
ws["A1"] = "Retail Sales Summary  -  Jan 2024 to Dec 2025"
ws["A1"].font = TITLE_FONT
ws.merge_cells("A1:D1")

# KPI block (rows 3-6)
ws["B2"] = "Key Metrics"
ws["B2"].font = SECTION_FONT
kpis = [
    ("Total Sales (PKR)", "=SUM(Clean_Data!H:H)", MONEY_FMT),
    ("Total Orders", "=COUNTA(Clean_Data!B:B)-1", '#,##0'),
    ("Avg Order Value (PKR)", "=IF(C4=0,0,C3/C4)", MONEY_FMT),
    ("Total Quantity Sold", "=SUM(Clean_Data!F:F)", '#,##0'),
]
for i, (label, formula, fmt) in enumerate(kpis):
    r = 3 + i
    ws.cell(row=r, column=2, value=label).font = Font(bold=True)
    c = ws.cell(row=r, column=3, value=formula)
    c.number_format = fmt

# Sales by Category (rows 8-13)
ws["A8"] = "Sales by Category"
ws["A8"].font = SECTION_FONT
for col, h in enumerate(["Category", "Total Sales (PKR)", "Orders", "Share %"], start=1):
    c = ws.cell(row=8, column=col, value=h)
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="D9E2F3")
for i, cat in enumerate(CATEGORIES):
    r = 9 + i
    ws.cell(row=r, column=1, value=cat)
    ws.cell(row=r, column=2, value=f"=SUMIFS(Clean_Data!$H:$H,Clean_Data!$D:$D,$A{r})").number_format = MONEY_FMT
    ws.cell(row=r, column=3, value=f"=COUNTIFS(Clean_Data!$D:$D,$A{r})").number_format = '#,##0'
    ws.cell(row=r, column=4, value=f"=IF($C$3=0,0,B{r}/$C$3)").number_format = PCT_FMT
ws["A13"] = "Grand Total"
ws["A13"].font = Font(bold=True)
for col, fmt in [(2, MONEY_FMT), (3, '#,##0'), (4, PCT_FMT)]:
    c = ws.cell(row=13, column=col, value=f"=SUM({chr(64 + col)}9:{chr(64 + col)}12)")
    c.number_format = fmt
    c.font = Font(bold=True)

# Sales by Region (rows 15-20)
ws["A15"] = "Sales by Region"
ws["A15"].font = SECTION_FONT
for col, h in enumerate(["Region", "Total Sales (PKR)", "Orders", "Share %"], start=1):
    c = ws.cell(row=15, column=col, value=h)
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="D9E2F3")
for i, reg in enumerate(REGIONS):
    r = 16 + i
    ws.cell(row=r, column=1, value=reg)
    ws.cell(row=r, column=2, value=f"=SUMIFS(Clean_Data!$H:$H,Clean_Data!$C:$C,$A{r})").number_format = MONEY_FMT
    ws.cell(row=r, column=3, value=f"=COUNTIFS(Clean_Data!$C:$C,$A{r})").number_format = '#,##0'
    ws.cell(row=r, column=4, value=f"=IF($C$3=0,0,B{r}/$C$3)").number_format = PCT_FMT
ws["A20"] = "Grand Total"
ws["A20"].font = Font(bold=True)
for col, fmt in [(2, MONEY_FMT), (3, '#,##0'), (4, PCT_FMT)]:
    c = ws.cell(row=20, column=col, value=f"=SUM({chr(64 + col)}16:{chr(64 + col)}19)")
    c.number_format = fmt
    c.font = Font(bold=True)

# Sales by Month (rows 22-47)
ws["A22"] = "Sales by Month"
ws["A22"].font = SECTION_FONT
for col, h in enumerate(["Month", "Total Sales (PKR)", "Orders", "YoY Growth %"], start=1):
    c = ws.cell(row=22, column=col, value=h)
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="D9E2F3")
MONTH_NAMES = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
               "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
for i, (year, month, _) in enumerate(MONTHS):
    r = 23 + i
    ws.cell(row=r, column=1, value=f"{MONTH_NAMES[month - 1]} {year}")
    ny, nm = (year + 1, 1) if month == 12 else (year, month + 1)
    ws.cell(row=r, column=2, value=(
        f"=SUMIFS(Clean_Data!$H:$H,Clean_Data!$A:$A,\">=\"&DATE({year},{month},1),"
        f"Clean_Data!$A:$A,\"<\"&DATE({ny},{nm},1))")).number_format = MONEY_FMT
    ws.cell(row=r, column=3, value=(
        f"=COUNTIFS(Clean_Data!$A:$A,\">=\"&DATE({year},{month},1),"
        f"Clean_Data!$A:$A,\"<\"&DATE({ny},{nm},1))")).number_format = '#,##0'
    if i >= 12:
        ws.cell(row=r, column=4, value=f"=IF(B{r - 12}=0,0,(B{r}-B{r - 12})/B{r - 12})").number_format = PCT_FMT
    else:
        ws.cell(row=r, column=4, value="n/a")
ws["A47"] = "Grand Total"
ws["A47"].font = Font(bold=True)
for col, fmt in [(2, MONEY_FMT), (3, '#,##0')]:
    c = ws.cell(row=47, column=col, value=f"=SUM({chr(64 + col)}23:{chr(64 + col)}46)")
    c.number_format = fmt
    c.font = Font(bold=True)

# Helper: all products (F8:H31)
ws["F8"] = "Product"
ws["G8"] = "Total Sales (PKR)"
ws["H8"] = "Orders"
for col in (6, 7, 8):
    c = ws.cell(row=8, column=col)
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="D9E2F3")
ALL_PRODUCTS = [p[0] for cat in CATEGORIES for p in PRODUCTS[cat]]
for i, prod in enumerate(ALL_PRODUCTS):
    r = 9 + i
    ws.cell(row=r, column=6, value=prod)
    ws.cell(row=r, column=7, value=f"=SUMIFS(Clean_Data!$H:$H,Clean_Data!$E:$E,$F{r})").number_format = MONEY_FMT
    ws.cell(row=r, column=8, value=f"=COUNTIFS(Clean_Data!$E:$E,$F{r})").number_format = '#,##0'
HELPER_LAST = 8 + len(ALL_PRODUCTS)  # 31

# Top 10 Products (rows 49-59)
ws["A49"] = "Top 10 Products by Sales"
ws["A49"].font = SECTION_FONT
for col, h in enumerate(["Rank", "Product", "Total Sales (PKR)", "Orders"], start=1):
    c = ws.cell(row=49, column=col, value=h)
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="D9E2F3")
for i in range(10):
    r = 50 + i
    ws.cell(row=r, column=1, value=i + 1).number_format = '0'
    ws.cell(row=r, column=3, value=f"=LARGE($G$9:$G${HELPER_LAST},$A{r})").number_format = MONEY_FMT
    ws.cell(row=r, column=2, value=f"=INDEX($F$9:$F${HELPER_LAST},MATCH($C{r},$G$9:$G${HELPER_LAST},0))")
    ws.cell(row=r, column=4, value=f"=INDEX($H$9:$H${HELPER_LAST},MATCH($C{r},$G$9:$G${HELPER_LAST},0))").number_format = '#,##0'

ws["A61"] = ("All figures above are formulas (SUMIFS / COUNTIFS / LARGE / INDEX-MATCH) "
             "pointing at the Clean_Data sheet. Change the data and the summary updates.")
ws["A61"].font = Font(italic=True, size=10, color="595959")
ws.merge_cells("A61:D61")

for col, w in {"A": 16, "B": 20, "C": 14, "D": 14, "F": 24, "G": 20, "H": 12}.items():
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A2"
ws.sheet_properties.pageSetUpPr.fitToPage = True

# ------------------------------------------------------------- Dashboard
dash = wb.create_sheet("Dashboard")
dash["A1"] = "Retail Sales Dashboard  -  Jan 2024 to Dec 2025"
dash["A1"].font = Font(bold=True, size=16, color="1F4E78")
dash.merge_cells("A1:P1")
dash["A2"] = "Day 1 of 5 - foundation build. Charts are linked to the Summary sheet."
dash["A2"].font = Font(italic=True, size=11, color="595959")
dash.merge_cells("A2:P2")

dash["A4"] = "Total Sales (PKR)"
dash["A4"].font = Font(bold=True)
dash["B4"] = "=Summary!C3"
dash["B4"].number_format = MONEY_FMT
dash["B4"].font = Font(bold=True, size=13, color="1F4E78")
dash["A5"] = "Total Orders"
dash["A5"].font = Font(bold=True)
dash["B5"] = "=Summary!C4"
dash["B5"].number_format = '#,##0'
dash["B5"].font = Font(bold=True, size=13, color="1F4E78")
dash["A6"] = "Avg Order Value (PKR)"
dash["A6"].font = Font(bold=True)
dash["B6"] = "=Summary!C5"
dash["B6"].number_format = MONEY_FMT
dash["B6"].font = Font(bold=True, size=13, color="1F4E78")
dash.column_dimensions["A"].width = 22
dash.column_dimensions["B"].width = 18

line = LineChart()
line.title = "Monthly Sales Trend (PKR)"
line.style = 2
line.height = 7.5
line.width = 15
line.y_axis.title = "PKR"
line.x_axis.title = "Month"
line.y_axis.numFmt = '#,##0'
line.legend = None
data = Reference(ws, min_col=2, min_row=22, max_row=46)
cats = Reference(ws, min_col=1, min_row=23, max_row=46)
line.add_data(data, titles_from_data=True)
line.set_categories(cats)
dash.add_chart(line, "A8")

bar = BarChart()
bar.type = "col"
bar.title = "Sales by Category (PKR)"
bar.style = 10
bar.height = 7.5
bar.width = 15
bar.y_axis.title = "PKR"
bar.y_axis.numFmt = '#,##0'
bar.legend = None
bar.dataLabels = DataLabelList()
bar.dataLabels.showVal = True
data = Reference(ws, min_col=2, min_row=8, max_row=12)
cats = Reference(ws, min_col=1, min_row=9, max_row=12)
bar.add_data(data, titles_from_data=True)
bar.set_categories(cats)
dash.add_chart(bar, "A24")

pie = PieChart()
pie.title = "Sales by Region"
pie.height = 7.5
pie.width = 13
pie.dataLabels = DataLabelList()
pie.dataLabels.showCatName = True
pie.dataLabels.showPercent = True
data = Reference(ws, min_col=2, min_row=15, max_row=19)
cats = Reference(ws, min_col=1, min_row=16, max_row=19)
pie.add_data(data, titles_from_data=True)
pie.set_categories(cats)
dash.add_chart(pie, "J8")

wb.save(XLSX)
print(f"Workbook saved: {XLSX}")

# ------------------------------------------------------------ verify
print("\n--- VERIFICATION ---")
wb2 = openpyxl.load_workbook(XLSX)
print("Sheets:", wb2.sheetnames)
for name in ["Raw_Data", "Clean_Data"]:
    s = wb2[name]
    tables = list(s.tables.values())
    print(f"{name}: rows={s.max_row} (incl header), cols={s.max_column}, "
          f"tables={[t.displayName for t in tables]}")
    assert s.max_row == (len(raw_rows) if name == "Raw_Data" else len(clean_rows)) + 1

s = wb2["Summary"]
formulas = [c.value for row in s.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith("=")]
print(f"Summary: {len(formulas)} formula cells")
from collections import Counter
print("Formula types:", dict(Counter(f.split('(')[0] for f in formulas)))

d = wb2["Dashboard"]
print(f"Dashboard: {len(d._charts)} charts "
      f"({[type(c).__name__ for c in d._charts]})")
assert len(d._charts) == 3

with open(CSV_PATH, newline="", encoding="utf-8") as f:
    csv_rows = list(csv.reader(f))
print(f"CSV: {len(csv_rows) - 1} data rows + header")
assert len(csv_rows) - 1 == len(raw_rows)

# Totals reconcile: clean total == category sums == region sums == month sums
clean_total = sum(r["Total Sales"] for r in clean_rows)
cat_total = sum(sum(r["Total Sales"] for r in clean_rows if r["Category"] == c) for c in CATEGORIES)
reg_total = sum(sum(r["Total Sales"] for r in clean_rows if r["Region"] == rg) for rg in REGIONS)
mon_total = 0
for (y, m, _) in MONTHS:
    mon_total += sum(r["Total Sales"] for r in clean_rows
                     if isinstance(r["Date"], date) and r["Date"].year == y and r["Date"].month == m)
print(f"Clean total: PKR {clean_total:,}")
print(f"Category sum: PKR {cat_total:,} | Region sum: PKR {reg_total:,} | Month sum: PKR {mon_total:,}")
assert clean_total == cat_total == reg_total == mon_total
print("Totals reconcile: OK")

# Top 10 check (Python-side, mirrors the LARGE/INDEX-MATCH logic)
from collections import defaultdict
prod_tot = defaultdict(int)
for r in clean_rows:
    prod_tot[r["Product"]] += r["Total Sales"]
top10 = sorted(prod_tot.items(), key=lambda kv: -kv[1])[:10]
print("Top 3 products (Python check):")
for p, t in top10[:3]:
    print(f"  {p}: PKR {t:,}")
print("\nMessy rows documented:")
for oid, loc, issue in MESSY_INFO:
    print(f"  {oid} | {loc} | {issue}")
print("\nVERIFICATION PASSED")
