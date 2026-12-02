# Retail Sales Dashboard - Advanced Excel Project

Hi, I am Bilal Ajmal, a Data Science graduate from UET Taxila. This is my first
portfolio project, an Advanced Excel dashboard built on a realistic retail
sales dataset from Pakistan. I built it over five days, and this is the day 1
foundation: the dataset, the cleaning, the summary formulas and the first
charts. The dashboard is not finished yet. Days 2 to 5 will add the Power
Query and Power Pivot work inside Excel, polish the charts and finish the
documentation.

## What this project does

It answers the questions a retail store owner actually asks:

- How much did we sell, and is it growing month to month?
- Which product category makes the money, and which one brings the orders?
- Which city sells the most?
- Which products are the top sellers?
- What is the average order worth?

Everything on the Dashboard sheet is linked to formula tables on the Summary
sheet, so when the data changes, the numbers and the charts update by
themselves. There are no hardcoded totals anywhere in the summary.

## The dataset

I generated the data myself with a Python script (seed 42, so anyone can
reproduce it). It covers 24 months, January 2024 to December 2025.

- **Raw_Data:** 4,007 rows. **Clean_Data:** 4,002 rows.
- **Columns:** Date, OrderID, Region, Category, Product, Quantity,
  Unit Price, Total Sales, Payment Method, Salesperson.
- **Regions:** Lahore, Karachi, Islamabad, Rawalpindi.
- **Categories:** Electronics, Clothing, Grocery, Home. 23 products in total.
- **Payment methods:** Cash, Debit Card, Credit Card, JazzCash, Easypaisa,
  Bank Transfer.
- **Salespeople:** 10, two or three per city.
- **Total sales (clean data):** PKR 202,960,650 across 4,002 orders.
  Average order value is PKR 50,715 and total quantity sold is 10,542 units.

I built seasonality into the data on purpose. Sales rise in Ramadan and
around Eid (March and April), again in June for Eid al-Adha, and in November
and December for 11.11, winter shopping and year end sales. Electronics sell
more in the summer months because of air conditioners, and winter clothing
sells more from November to January. The monthly trend chart shows these
peaks clearly, which is the whole point. Real data has a shape to it.

### One thing the data taught me already

Electronics is 75.2% of the revenue (PKR 152,543,950) but only 1,025 orders.
Grocery and Clothing bring more orders (1,202 and 1,193) and far less money.
So the store makes its money on a small number of big ticket items, and its
footfall on grocery and clothing. That value versus volume split is the most
useful thing in this dashboard, and it only shows up when you look at orders
and sales side by side.

- Sales by region: Lahore PKR 69,296,250 (34.1%), Karachi PKR 55,513,600
  (27.4%), Islamabad PKR 43,938,100 (21.6%), Rawalpindi PKR 34,212,700 (16.9%).
- Top product: Air Conditioner, PKR 36,896,750, followed by LED TV and Laptop.

## The messy rows (I put them there on purpose)

Real data is never clean, so I added 7 messy rows to the raw data and I am
documenting them here instead of hiding them:

| OrderID | Location | Problem |
| --- | --- | --- |
| ORD-2025-04001 | Raw_Data row 4002 | Quantity blank, Total Sales blank |
| ORD-2025-04002 | Raw_Data row 4003 | Quantity blank, Total Sales blank |
| ORD-2025-04003 | Raw_Data row 4004 | Quantity blank, Total Sales blank |
| ORD-2024-00500 | Raw_Data row 4005 | Exact duplicate of an earlier row |
| ORD-2024-01500 | Raw_Data row 4006 | Exact duplicate of an earlier row |
| ORD-2025-04004 | Raw_Data row 4007 | Date stored as text, "15-03-2024" (dd-mm-yyyy) |
| ORD-2025-04005 | Raw_Data row 4008 | Date stored as text, "March 22, 2025" |

The cleaning removes the 3 blank rows and the 2 duplicates, and fixes the 2
text dates into real dates. That is why Clean_Data has 4,002 rows while
Raw_Data has 4,007.

## How the workbook is organised

- **Raw_Data:** the full dataset as an Excel Table, messy rows included.
- **Clean_Data:** the cleaned dataset as an Excel Table.
- **Summary:** KPI block plus four formula tables: sales by category, sales
  by region, sales by month with year on year growth, and top 10 products.
  Built with SUMIFS, COUNTIFS, LARGE and INDEX-MATCH. No hardcoded totals.
- **Dashboard:** three charts linked to the Summary tables: a monthly sales
  trend line chart, a sales by category bar chart, and a sales by region pie
  chart, plus the three headline KPIs.

## Cleaning with Power Query (the steps I apply in Excel Desktop)

Day 1 note, to be honest about the process: I generated the data and did
the first cleaning pass in Python so the workbook works end to end. On day 2
I will redo the same cleaning with Power Query inside Excel, so the whole
flow lives in the workbook and anyone can repeat it from Raw_Data. These are
the steps:

1. Select the Raw_Data table, then Data > From Table/Range to load it into
   Power Query.
2. Fix the Date column. The two text dates fail a plain type change, so I
   transform the column with a try/otherwise step. In M logic:
   `Table.TransformColumns(Source, {{"Date", each try Date.FromText(_, "en-GB") otherwise Date.FromText(_, "en-US"), type date}})`
   This reads "15-03-2024" as day-first and "March 22, 2025" as month-name
   format, and both become real dates.
3. Remove the blank rows. Select the Quantity column, open the filter, and
   uncheck blank (null). In M logic:
   `Table.SelectRows(PreviousStep, each [Quantity] <> null)`.
   This removes ORD-2025-04001, 04002 and 04003.
4. Remove duplicates. Select all columns, then Home > Remove Rows >
   Remove Duplicates. In M logic:
   `Table.Distinct(PreviousStep)`.
   This removes the second copies of ORD-2024-00500 and ORD-2024-01500.
5. Add a validation column to prove the money is right. Add Column >
   Custom Column called Check with the formula
   `[Quantity] * [Unit Price] - [Total Sales]`.
   Filter it to 0 only. Every row passes, which confirms Total Sales equals
   Quantity times Unit Price on all 4,002 rows. Then delete the Check column.
6. Set the column types properly: Date as date, Quantity as whole number,
   Unit Price and Total Sales as decimal number (currency), the rest as text.
7. Close and Load To > Only Create Connection, and tick "Add this data to
   the Data Model". The query result is the Clean_Data table.

## Power Pivot data model and measures

The model is simple on purpose: one fact table and one calendar table.

- **Clean_Data** (fact): one row per order line, 4,002 rows.
- **Calendar** (dimension): one row per day from 1 Jan 2024 to 31 Dec 2025,
  built in DAX with
  `Calendar = ADDCOLUMNS(CALENDAR(DATE(2024,1,1), DATE(2025,12,31)), "Year", YEAR([Date]), "Month", MONTH([Date]), "MonthName", FORMAT([Date], "mmm yyyy"), "YearMonth", FORMAT([Date], "yyyy-mm"))`.
- **Relationship:** Calendar[Date] to Clean_Data[Date], one to many, single
  direction. This is what makes the year on year measure work.

Measures I use in the model:

```
Total Sales = SUM(Clean_Data[Total Sales])

Total Orders = DISTINCTCOUNT(Clean_Data[OrderID])

Total Quantity = SUM(Clean_Data[Quantity])

Avg Order Value = DIVIDE([Total Sales], [Total Orders])

Sales YoY % =
DIVIDE(
    [Total Sales] - CALCULATE([Total Sales], SAMEPERIODLASTYEAR('Calendar'[Date])),
    CALCULATE([Total Sales], SAMEPERIODLASTYEAR('Calendar'[Date]))
)
```

The Summary sheet mirrors the same logic with plain Excel formulas
(SUMIFS by month, and for year on year growth the 2025 month minus the same
month in 2024, divided by the 2024 month). I keep both, because the sheet
formulas are transparent and easy to audit, while the DAX measures are what
a Power Pivot dashboard actually runs on.

## Files in this folder

- `Retail-Sales-Dashboard.xlsx` - the workbook (Raw_Data, Clean_Data,
  Summary, Dashboard).
- `Retail-Sales-Raw-Data.csv` - the raw dataset, 4,007 rows plus header.
- `build-dashboard.py` - the script that generated the dataset and built the
  workbook, so the whole thing is reproducible.
- `README.md` - this file.

## What I learned

- Big ticket items decide the revenue story. Electronics is only a quarter of
  the orders and three quarters of the money. If I had only looked at order
  counts, I would have said grocery and clothing run the store, and I would
  have been wrong about the money.
- SUMIFS with date ranges is the most useful Excel skill in this project.
  The monthly table is one formula pattern copied down 24 rows, with
  `">="&DATE(year,month,1)` and `"<"&DATE(next year,next month,1)`, and it
  just works.
- Top 10 lists are easy once you stop fighting them. A helper table with one
  SUMIFS per product, then LARGE to pick the values and INDEX-MATCH to get
  the names back, is cleaner than any nested IF I tried first.
- Charts only work if the data behind them is honest. When my bar chart
  looked wrong, the chart was fine, my reading of the numbers was wrong. I
  checked the chart references in the file and recomputed the totals three
  ways before I believed the chart. That check is now part of how I work.
- Documenting messy data beats hiding it. The 7 messy rows are the most
  useful part of the raw data, because they are what the cleaning steps are
  for. A dataset with no problems teaches nothing about cleaning.

## What is left (days 2 to 5)

- Day 2: apply the Power Query steps above in Excel Desktop and rebuild
  Clean_Data from Raw_Data inside the workbook.
- Day 3: build the Power Pivot model and the DAX measures, polish the
  charts (the pie chart labels are crowded and the dashboard spills across
  pages when printed), and add slicers for region and category.
- Day 4: final check of every formula and chart, write up the findings as a
  short insights page, and record a video walkthrough of the dashboard.
- Day 5: push to GitHub with a proper commit history and publish the
  portfolio page.
