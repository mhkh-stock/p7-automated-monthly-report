# P7 — Automated Monthly Report: Full Documentation

I am Muhammad Hashir. I built this project as a sample delivery for a service I offer small shops: a monthly sales report that rebuilds
itself instead of being rebuilt by hand every month.

This document explains the whole project in order. It covers the problem, the data, the build, the formulas, the checks, and the limits.
Every number in this document comes from the code or the sample data in this repo. I checked each number before writing it.

One warning first. The shop in this sample, "CityMart", is fictional. All 560 sales lines are SAMPLE data. I generated them with a script in
this repo. No real business and no real sales are involved. The automation is the real product here. The numbers only prove that the
automation works.

## 1. Overview

This project turns a list of monthly sales lines into a finished monthly report.

The input is one CSV file. Each row is one order line. The output is one Excel workbook with three sheets:

- **Data** — the raw sales lines, held as an Excel Table.
- **Summary** — the report month at a glance. Revenue, growth, orders, average order value, revenue by category, and a bar chart.
- **Monthly Trend** — one row per month, with revenue, orders, average order value, and a line chart.

The key design choice is simple. I did not type any total into the Summary or Monthly Trend sheets. Every number there is a live Excel
formula over the Data sheet. When the data changes, the numbers change. There is no typed total that can go stale.

I also built the same report for Google Sheets. The file `apps_script/monthly_report_automation.gs` rebuilds a Summary sheet inside Google
Sheets. It can also run on its own on the 1st of every month. Some clients live in Excel. Some live in Google Sheets. I wanted the same
logic to work in both places.

The sample covers three months: July, August, and September 2026. The report month is September 2026, because that is the latest month in
the data. The builder finds the report month by itself. I do not hard-code it.

The tools are plain on purpose:

- Python 3 with openpyxl 3.1.2, pinned in `requirements.txt`.
- Excel or Google Sheets, which is the tool the client already uses.
- Google Apps Script for the Sheets version.

There is no database, no server, and no paid service in this project.

## 2. Business problem

Every month, somebody in a small shop rebuilds the same report by hand.

They copy the month's sales into a sheet. They re-total the revenue. They work out the growth against last month. They rebuild the same
charts. They write the same summary again with new numbers.

This takes real time, often the better part of a day. Worse, it is easy to get wrong. One row pasted in the wrong place and the month-on-
month number is wrong. Nobody notices, because the report still looks finished.

The business question behind this project is:

> "Give me last month's numbers, versus the month before, without > anyone spending a day building > the report — and > make next month's >
> report build itself the same way."

So the real problem is not one report. The real problem is the same report, every month, built the same way, with no hand-typed totals.

That gave me three requirements for the build:

1. The totals must be formulas, not typed values. A typed value is where manual reports go wrong.
2. The report month must be found from the data. Next month should not need me to edit the file by hand.
3. The trend must sit next to the single month. One strong month is not a trend, and the owner should never mistake it for one.

## 3. What it delivers

The deliverable is `outputs/monthly_report_SAMPLE.xlsx`. It is in this repo, ready to open. It has three sheets.

**Data sheet.** All 560 SAMPLE order lines. The range A1:G561 is an Excel Table named `SalesData`. The header row is bold. Column widths are
set so the sheet reads cleanly on open.

**Summary sheet.** The report month, September 2026, on one page:

- Report-month revenue: PKR 2,862,500.
- Previous-month revenue: PKR 2,471,500.
- Month-on-month growth: +15.82%.
- Report-month orders: 205.
- Average order value: PKR 13,963.
- Revenue by category for the report month, with each category's share of the month.
- A bar chart of revenue by category.

Every one of those values is a formula. I explain each formula in section 7.

**Monthly Trend sheet.** One row per month in the data. Each row has the month, its revenue, its order count, and its average order value. A
line chart shows revenue across the three months. All of these cells are formulas too.

**Google Sheets version.** `apps_script/monthly_report_automation.gs` adds a "Monthly Report" menu to a Google Sheet. One click rebuilds the
Summary sheet from a Data sheet in the same layout. A second function, `setupMonthlyTrigger()`, switches on an automatic run on the 1st of
every month at 09:00. The Sheets version builds Summary only. It does not build the Monthly Trend sheet. I state this limit in the script
header and again in section 12.

**Checks.** `src/checks.py` runs 17 checks over the data and the workbook. All 17 pass on the sample. Section 9 lists what they cover.

**Package note.** `PACKAGE-NOTE.md` describes how I sell this as a service, with three tiers. That file is about the offer, not the build,
so I only mention it here and in the file list.

What this project does not deliver is just as clear. It does not connect to a point-of-sale system. It does not clean a messy source file.
It does not send the report anywhere by itself in the Excel version. Section 12 covers these limits in full.

## 4. Data

The data file is `data/raw/sales_SAMPLE.csv`. It is in this repo.

It holds 560 SAMPLE order lines for the fictional shop CityMart. The months are July 2026 (170 lines), August 2026 (185 lines), and
September 2026 (205 lines). The counts rise month by month, which is why the sample shows growth.

I generated the file with `src/generate_sample_data.py`. The script uses random seed 42. Re-running it reproduces the identical CSV, byte
for byte in content. This matters for checking: anyone can regenerate the data and get the same numbers I report here.

The generator works from a fixed product list. There are 10 products across 4 categories:

| Category | Products (unit price in PKR) |
|---|---|
| Electronics | LED Desk Lamp (4,200), Bluetooth Speaker (6,500), Wireless Mouse (2,800) |
| Kitchen | Stainless Steel Kettle (5,400), Non-stick Pan Set (8,900), Ceramic Dinner Set (12,500) |
| Furniture | Office Chair (18,900), Wooden Bookshelf (15,400) |
| Stationery | Notebook Pack (5) (1,200), Pen Set (10) (950) |

Each line picks one product at random. The quantity is 1, 2, or 3, weighted toward 1. In the sample, 277 lines have quantity 1, 195 lines
have quantity 2, and 88 lines have quantity 3. The day of the month is random from 1 to 28. The amount is always quantity times unit price.

The CSV has 7 columns:

| Column | Type | Meaning |
|---|---|---|
| `order_id` | text, unique | One row per order line, for example `ORD-1001`. All 560 values are unique. |
| `date` | date, `YYYY-MM-DD` | The order date. The month part drives the report. |
| `product` | text | One of the 10 products above. |
| `category` | text | Electronics, Furniture, Kitchen, or Stationery. |
| `qty` | integer 1–3 | Units on the line. |
| `unit_price_pkr` | integer (PKR) | Fixed per product in the sample. |
| `amount_pkr` | integer (PKR) | Always `qty × unit_price_pkr`. I verified this on all 560 rows. |

Two data facts are worth stating plainly.

First, one row is one order line, and each `order_id` appears once. So in this sample, counting lines and counting orders give the same
number. The report counts lines. If a real client's file had several lines under one order id, the "orders" figure would count lines, not
distinct orders. I note this again in section 12.

Second, the dates are stored as ISO text, `YYYY-MM-DD`. The Excel formulas read the first 7 characters to get the month. That is why the
format matters. A different date format would break the month match. The Apps Script version handles real date cells as well as text, which
I explain in section 7.

`data/README.md` holds the same data dictionary inside the repo, so the data explains itself without this document.

For a real client, I replace this CSV with their sales lines in the same 7 columns. Nothing else in the build changes.

## 5. Architecture / pipeline

The pipeline has three small scripts and one Apps Script file. Each one does one job.

```text
src/generate_sample_data.py
        │  writes (seed 42)
        ▼
data/raw/sales_SAMPLE.csv ──▶ src/build_report.py ──▶ outputs/monthly_report_SAMPLE.xlsx
        │                                                    Data / Summary / Monthly Trend
        └──────────────────▶ src/checks.py verifies the CSV and the workbook

apps_script/monthly_report_automation.gs
        └─ the same Summary logic inside Google Sheets, plus a monthly trigger
```

**Step 1: generate.** `src/generate_sample_data.py` writes the SAMPLE CSV. It is only needed to reproduce the sample. A real client's file
takes its place.

**Step 2: build.** `src/build_report.py` reads the CSV and builds the workbook with openpyxl. It works out the list of months in the data,
takes the latest month as the report month, and the month before it as the previous month. Then it writes the Data sheet, the Summary
formulas, the Monthly Trend formulas, and the two native Excel charts. It prints one line at the end: the row count, the months, and the
report month.

**Step 3: check.** `src/checks.py` recomputes the headline numbers from the CSV and opens the workbook to confirm its structure. It exits
with a failure code if any check fails. Section 9 gives the details.

**Sheets path.** The Apps Script file is a separate path to the same Summary. The client pastes order lines into a sheet named Data, in the
same 7-column layout. `buildMonthlyReport()` reads those rows, finds the latest and previous months, clears the old Summary, and writes
fresh KPI values, the category table, and a column chart. `onOpen()` adds the "Monthly Report" menu. `setupMonthlyTrigger()` creates the
monthly trigger once, and it checks first so re-running it does not create a duplicate trigger.

One design point runs through the whole build. The Python builder never calculates a KPI and writes the result. It writes formulas. Excel
and Google Sheets do the arithmetic when the file is opened. That is what makes the report stay correct when the data changes inside the
built range.

The one place this does not hold is a brand-new month. The formulas are built for the months and the row range present at build time. Adding
a new month means re-running the builder, which re-derives the report month and rebuilds both sheets. I am explicit about this in the
workbook itself, in the README, and in section 12. I would rather state the limit than let a client discover it.

## 6. Database design

This project has no database. I want to say that plainly instead of dressing up a spreadsheet as one.

A monthly report for one small shop does not need a database. The data is one flat list of order lines. A CSV file and a workbook hold it
well. Adding a database would add setup cost for the client and buy nothing at this size.

What stands in place of a database design is the structure of the flat data and the workbook:

- **One table of order lines.** The CSV is the source. The Data sheet is the same table inside the workbook, held as the Excel Table
  `SalesData` over A1:G561.
- **The key is `order_id`.** It is unique across all 560 rows. There are no other tables to join to, so there are no foreign keys.
- **Product and category are plain text on each line.** In a database I might split them into their own tables. Here that would only make
  the client's file harder to prepare. The category text is what the Summary formulas group by.
- **Derived values are not stored.** Revenue by month, growth, and category shares exist only as formulas. Nothing derived is saved as a
  typed value, so stored data and reported data cannot drift apart.
- **The month is derived from the date.** There is no separate month column. The formulas take the first 7 characters of the ISO date. This
  keeps the client's file to 7 simple columns.

If a client outgrew this — many shops, many years, several users editing at once — the honest next step would be a real database and a
reporting tool on top. That is a different project. For one shop's monthly report, the flat file is the right size.

## 7. Transformation & analysis logic

All of the analysis lives in formulas. This section lists every formula the builder writes, so the logic can be checked cell by cell.

### Month matching

The Data sheet holds dates as ISO text in column B, amounts in column G, and categories in column D. Data rows run from row 2 to row 561 in
the sample.

To total one month, the builder writes a `SUMPRODUCT` formula. For the report month, cell B5 of Summary holds:

```text
=SUMPRODUCT((LEFT(Data!$B$2:$B$561,7)="2026-09")*Data!$G$2:$G$561)
```

In plain words: take the rows whose date starts with `2026-09`, and add up their amounts. `SUMPRODUCT` does this without a helper column. I
chose it because it works the same in Excel and Google Sheets, and it does not need the data to be sorted.

The row range and the month text are written at build time from the data. That is the limit I keep repeating: a new month needs a rebuild,
because the month text inside the formula must change.

### Summary KPIs

- **B5, report-month revenue:** the `SUMPRODUCT` above.
- **B6, previous-month revenue:** the same formula with `"2026-08"`. If the data has only one month, B6 is the plain value 0.
- **B7, month-on-month growth:** `=IF(B6=0,"n/a",B5/B6-1)`, shown as a percentage with two decimals. The `IF` guard means a one-month file
  shows "n/a" instead of a divide-by-zero error.
- **B8, report-month orders:** a `SUMPRODUCT` count of the report month's rows.
- **B9, average order value:** `=IF(B8=0,0,B5/B8)`, revenue divided by orders, guarded against zero orders.

### Revenue by category

Summary rows 13 to 16 hold the four categories, in alphabetical order: Electronics, Furniture, Kitchen, Stationery. Each revenue cell adds a
second condition to the `SUMPRODUCT`: the month must match and the category must match. The Share column divides the category revenue by B5,
guarded so a zero month shows 0 instead of an error. The bar chart reads this small table, so the chart can never disagree with the numbers
next to it.

### Monthly Trend

The Monthly Trend sheet holds one row per month: 2026-07, 2026-08, 2026-09. Revenue and orders use the same two `SUMPRODUCT` shapes, but the
month comes from the row's own month cell instead of a fixed text value. Average order value is revenue divided by orders for that row, with
the same zero guard. The line chart reads the revenue column.

### Google Sheets logic

The Apps Script version computes the same figures in JavaScript and writes values, not formulas. Each run recalculates from whatever is in
the Data sheet at that moment. That is the trade: the Sheets version must be re-run after new lines are pasted, or left to the monthly
trigger. In return, it needs no Python and no rebuild step outside Sheets.

One detail in the script is worth recording. Dates pasted into Google Sheets often become real date values, not text. Taking the first 7
characters of a date value gives text like "Mon Sep", not "2026-09". So the script has a `monthOf()` helper. It formats real dates as `yyyy-
MM` in the spreadsheet's time zone, and it accepts plain `yyyy-MM-dd` text as it is. Without this, the Sheets version would silently group
months wrongly.

The script also removes old charts before writing new ones. Clearing a sheet in Apps Script does not remove its charts. Without that step,
every run would stack another chart on the Summary.

### What I deliberately did not do

I did not add forecasting, seasonality, or product-level profit. The sample has three months and no cost data. A forecast on three points
would be decoration, not analysis. The report answers the monthly question well and stops there.

## 8. Outputs

The project produces one main output and keeps its inputs beside it.

**`outputs/monthly_report_SAMPLE.xlsx`** — the deliverable, in this repo. Three sheets:

| Sheet | Contents | Size in the sample |
|---|---|---|
| Data | 560 SAMPLE order lines as the `SalesData` table | A1:G561 |
| Summary | 5 KPIs, category table with shares, 1 bar chart | A1:C16 plus chart |
| Monthly Trend | 3 month rows, 1 line chart, run-next-month note | A1:D10 plus chart |

I reopened the workbook and confirmed these sheet names, ranges, and chart counts directly. The checks script confirms them too.

A note on reading the file with code: openpyxl writes formulas, not calculated values. A program that reads the workbook without calculating
formulas will see the formula text in B5, not 2,862,500. The numbers appear when the file is opened in Excel or Google Sheets, which
calculate the formulas. This is normal for a formula-driven workbook, and it is why my checks assert the formula strings and recompute the
values from the CSV separately.

**`data/raw/sales_SAMPLE.csv`** — the 560 SAMPLE lines the workbook is built from. It is an input, but I list it here because it is also the
proof trail: every number in the workbook traces back to this file.

**The Apps Script file** is an output of a different kind. It is the deliverable for a Google Sheets client: paste it into their sheet, run
it once from the menu, and optionally switch on the monthly trigger.

There are no PDF or image outputs in this project. The workbook is the report.

## 9. Data-quality checks

`src/checks.py` holds 17 checks. I ran it on the sample and all 17 pass. The script recomputes values from the CSV. It does not trust the
workbook, and it does not trust the README.

The checks fall into three groups.

**Numbers recomputed from the CSV (9 checks):**

1. Row count is 560.
2. July revenue is PKR 1,987,250.
3. August revenue is PKR 2,471,500.
4. September revenue is PKR 2,862,500.
5. Grand total for July to September is PKR 7,321,250.
6. September orders are 205.
7. September month-on-month growth is about +15.8% (the script computes 15.82% and allows a small tolerance).
8. September category revenues sum back to the September total.
9. September's top category is Furniture.

**Workbook structure (7 checks):**

10. Sheets are Data, Summary, Monthly Trend, in that order.
11. Data sheet has 561 rows including the header.
12. Summary B5 is a live formula, starting with `=`.
13. Summary B7 is the growth formula over B5 and B6.
14. Summary has a chart.
15. Monthly Trend has a chart.
16. The Apps Script file exists.

**Edge case (1 check):**

17. A file with only one month still builds. The check builds a September-only copy in a temporary folder and confirms that previous-month
    revenue is 0 and the growth cell holds the "n/a" formula. A new client with one month of history should get a working report, not a
    crash.

Beyond the script, I verified a few things by hand for this document. All 560 `order_id` values are unique. Every `amount_pkr` equals `qty ×
unit_price_pkr`. The September category revenues are Furniture PKR 1,291,500, Kitchen PKR 1,080,400, Electronics PKR 431,300, and Stationery
PKR 59,300, which sum to PKR 2,862,500. I also rebuilt the whole project from a clean copy — generate, build, check — and all 17 checks
passed there too.

What the checks do not cover, I should state. They pin the SAMPLE's expected values. On a real client's data, the number checks would fail
by design until the expected values are updated to that client's figures. The structure checks would still apply. The checks also do not
test the Apps Script inside Google Sheets; that needs a live sheet, and I have not claimed otherwise.

## 10. How to run / reproduce

From a fresh clone of this repo, five steps reproduce the sample:

1. Clone the repo and move into its folder: `git clone https://github.com/mhkh-stock/p7-automated- monthly-report` then `cd p7-automated-
   monthly-report`.
2. Install the one pinned dependency: `pip install -r requirements.txt` (openpyxl 3.1.2).
3. Build the workbook: `python3 src/build_report.py`. It reads `data/raw/sales_SAMPLE.csv`, which is already in the repo, and writes
   `outputs/monthly_report_SAMPLE.xlsx`.
4. Run the checks: `python3 src/checks.py`. Expect "17 of 17 checks passed".
5. Open `outputs/monthly_report_SAMPLE.xlsx` in Excel or Google Sheets. The Summary shows September 2026 revenue of PKR 2,862,500 and growth
   of +15.82%.

Two optional paths, outside those five steps:

- To regenerate the SAMPLE data itself, run `python3 src/generate_sample_data.py` before step 3. Seed 42 makes the CSV identical to the one
  in the repo.
- For the Google Sheets version, paste `apps_script/monthly_report_automation.gs` into a sheet's Apps Script editor, put order lines in a
  sheet named Data with the same 7 headers, and run "Build this month's report" from the "Monthly Report" menu. Run `setupMonthlyTrigger()`
  once if the report should rebuild itself on the 1st of each month.

For a real client, replace `data/raw/sales_SAMPLE.csv` with their lines in the same 7 columns and re-run steps 3 and 4, updating the
expected values in `src/checks.py` to their figures first.

## 11. Results

These results describe the SAMPLE data. They show what the report surfaces. They are not claims about any real shop.

**Three rising months.** Revenue grew from PKR 1,987,250 in July to PKR 2,471,500 in August (+24.4%), then to PKR 2,862,500 in September
(+15.82%). The three-month total is PKR 7,321,250. This is exactly why the Monthly Trend sheet exists. September alone looks like one good
month. The trend shows steady growth across the quarter.

**Orders grew with revenue.** Lines rose from 170 in July to 185 in August to 205 in September. September's average order value is PKR
13,963 (2,862,500 divided by 205). Growth came from more orders, which the owner can see because orders and average order value sit next to
revenue on the Summary.

**One category carries the month.** Furniture is PKR 1,291,500 of September's PKR 2,862,500, about 45%. Kitchen follows at PKR 1,080,400.
Electronics is PKR 431,300 and Stationery is PKR 59,300. Inside Furniture, the Office Chair alone is PKR 737,100, the top product of the
month. The Ceramic Dinner Set is second at PKR 587,500. That is why the category chart sits on the Summary sheet, not buried in a tab. "What
drove the month" is the first question a shop owner asks.

**The automation held up.** All 17 checks pass. The one-month edge case builds correctly. A clean rebuild from the CSV reproduces the
workbook and passes the same checks. The formulas, not typed values, carry every headline number.

If this were a real client's report, my reading would be: growth is real across three months, it is order-led, and it leans heavily on
Furniture. The next question for the owner would be whether that Furniture strength is repeatable or one bulk buyer. The report cannot
answer that from these 7 columns, and I would not pretend it can.

## 12. Limitations & honest notes

I keep this section blunt. A client should know the edges before paying, not after.

- **SAMPLE data only.** CityMart is fictional. The 560 lines are generated, seed 42, three months, days 1 to 28 only. Real sales have month-
  end days, returns, discounts, and gaps. None of that is in the sample, so none of it is proven by the sample.
- **A new month needs a rebuild in Excel.** Pasting October's lines into Data does not move the Summary by itself. The formulas hold the
  build-time month text and row range. Re-running `src/build_report.py` re-derives the report month and rebuilds Summary and Monthly Trend.
  The workbook says this on the Summary sheet itself. The Google Sheets version avoids the Python step, and its trigger can run the rebuild
  monthly.
- **The Sheets version builds Summary only.** No Monthly Trend sheet in Google Sheets. Its KPI cells are values recalculated on each run,
  not live formulas.
- **"Orders" counts lines.** Each sample row has a unique `order_id`, so lines and orders match. If a client's file puts several lines under
  one order id, the orders figure and average order value will be per line, not per order. The fix would be a distinct-count formula, which
  I have not built.
- **Fixed 7-column layout and ISO dates.** The formulas assume the exact columns `order_id, date, product, category, qty, unit_price_pkr,
  amount_pkr` and `YYYY-MM-DD` dates in Excel. The Apps Script version also accepts real date cells.
- **No data cleaning.** A messy source file — mixed date formats, blank amounts, duplicate lines — will produce a wrong report or a failed
  build. Cleaning is a separate service in my packages. This project assumes clean lines in.
- **No POS or shop integration.** The data arrives as a CSV or a pasted sheet. Nothing connects live to a till or a store system.
- **No costs, so no profit.** The data has selling prices only. The report shows revenue, never margin. I do not estimate costs.
- **Checks pin the sample.** The expected values in `src/checks.py` are the sample's numbers. They must be updated before the checks mean
  anything on client data.
- **One shop, one currency.** All values are PKR. There is no multi-branch or multi-currency handling.

None of these limits break the core promise. The report builds itself from clean lines, the totals are formulas, and next month takes
minutes instead of a day. The limits mark where this project ends and a bigger engagement would begin.

## 13. File structure

Every file below is in this repo on GitHub. I checked the repo contents directly before writing this list. There are no local-only files in
this project: the CSV and the workbook are both committed.

```text
p7-automated-monthly-report/
├── README.md                  Project summary and verified numbers
├── DOCUMENTATION.md           This document
├── PACKAGE-NOTE.md            Service tiers and what is not included
├── LICENSE                    Licence file
├── requirements.txt           openpyxl==3.1.2, the only dependency
├── .gitignore                 Python and Excel temp-file rules
├── apps_script/
│   └── monthly_report_automation.gs
│                              Google Sheets version: menu, Summary
│                              rebuild, monthly trigger
├── data/
│   ├── README.md              Data dictionary for the sample CSV
│   └── raw/
│       └── sales_SAMPLE.csv   560 SAMPLE order lines, Jul–Sep 2026
├── outputs/
│   └── monthly_report_SAMPLE.xlsx
│                              The deliverable workbook: Data,
│                              Summary, Monthly Trend
└── src/
    ├── generate_sample_data.py  Writes the SAMPLE CSV, seed 42
    ├── build_report.py          Builds the workbook and formulas
    └── checks.py                17 checks over data and workbook
```

How the files connect, in one line each:

- `generate_sample_data.py` writes the CSV. Nothing else writes data.
- `build_report.py` reads the CSV and writes the workbook. It is the only file that creates the deliverable.
- `checks.py` reads the CSV and the workbook. It writes nothing.
- The Apps Script file stands alone. It reads a Data sheet inside Google Sheets and writes a Summary sheet there.
- `README.md` is the short version of this document. I left it untouched when adding this file.

That is the whole project. One CSV in, one workbook out, formulas doing the arithmetic, and a checks script keeping every number honest.
