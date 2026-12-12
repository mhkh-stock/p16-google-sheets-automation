# P16 — Google Sheets Automation Pack: Full Documentation

I am Muhammad Hashir. I built this project as a sample delivery for a service I offer small shops: a weekly sales report inside Google Sheets that rebuilds itself, so the owner stops re-typing the same table every Monday.

This document explains the whole project in order. It covers the problem, the data, the build, the calculations, the checks, and the limits. Every number in this document comes from the code or the sample data in this repo. I checked each number before writing it.

One warning first. The shop in this sample, "DailyNeeds Mart, Lahore", is fictional. All 295 sale lines are SAMPLE data. I generated them with a script in this repo. No real shop, customer, or payment is involved. The automation is the real product here. The numbers only prove that the automation works.

## 1. Overview

This project turns a list of daily sale lines into a weekly report, in three matching forms.

The main deliverable is `apps_script/weekly_report_automation.gs`. It is a Google Apps Script file. The client pastes it into their own Google Sheet once. After that, a "Weekly Report" menu appears in the sheet, and the script builds:

- A **Weekly Report** sheet: one row per week, one column per category, a Total column, a week-on-week growth column, and a top-category column. Every number is a live formula over the raw rows.
- A **Top Products** sheet: the top 5 products by revenue, also as live formulas.
- An optional **email summary**: the latest week's headlines sent to the owner's email address.
- An optional **Monday trigger**: the report rebuilds itself every Monday morning, with no clicks.

The same weekly report also exists in two other forms in this repo, on purpose:

- An **Excel workbook**, `outputs/weekly_report_SAMPLE.xlsx`, with the same sheets and the same formulas. A buyer who does not use Google Sheets can still open it and see exactly what the script produces.
- A **SQL version**, `sql/weekly_aggregation.sql`, which produces the same weekly table from a small SQLite database.

The three forms must agree. That is the design. If the Apps Script logic, the workbook formulas, and the SQL ever disagree, one of them is wrong, and the checks script is built to catch it. Section 9 explains how.

The sample covers 8 full weeks, Monday 7 September to Sunday 1 November 2026. It holds 295 sale lines across 56 days, 25 products, and 6 categories. Total revenue is PKR 570,445.

The tools are plain on purpose:

- Google Apps Script and Google Sheets formulas (SUMIFS, COUNTIF, SUMIF) for the client-facing automation.
- Python 3.12 with openpyxl 3.1.2, pinned in `requirements.txt`, for generating the sample, recomputing the numbers, and building the workbook.
- SQLite and plain SQL for the database version. SQLite is in the Python standard library, so nothing extra is installed for it.

There is no server, no paid service, and no login anywhere in this project. The script runs inside the client's own spreadsheet, under the client's own Google account.

## 2. Business problem

A small shop owner keeps daily sales in a sheet, or gets them from a till export. Every Monday, someone rebuilds the same weekly table by hand: add up each category, compare with last week, find the best product.

That manual rebuild has three costs. It takes time every single week. It produces typing mistakes sooner or later, and a wrong total is worse than no total. And because it is tedious, it gets skipped in busy weeks, so the owner stops seeing the trend at all.

The business question behind this project is:

> "Stop re-typing the same report every week — build it for me."

That gave me five requirements for the build:

1. **The report must rebuild from the raw rows.** No total is ever typed. Every figure is a formula over the client's own sale lines.
2. **It must live where the owner already works.** The owner uses Google Sheets, so the automation is an Apps Script inside their sheet, not a separate program they must learn.
3. **It must run without being remembered.** A Monday-morning trigger rebuilds the report. An email option sends the headlines to the owner.
4. **It must answer the owner's real questions.** Which week was best? Are we growing? Which category carries the shop? Which products earn the most? The report columns come from those questions.
5. **It must be provable before purchase.** A buyer cannot judge an Apps Script file by looking at it. So the repo carries an Excel demo of the exact output, the sample data, and 63 automated checks.

## 3. What it delivers

The delivery has four parts.

**The Apps Script**, `apps_script/weekly_report_automation.gs`. This is the product the client installs. It defines a menu with four actions: build the weekly report, email this week's summary, install the Monday 08:00 trigger, and remove the trigger. Section 7 walks through each function.

**The Excel demo workbook**, `outputs/weekly_report_SAMPLE.xlsx`. It is in this repo. It has four sheets: RawData (all 295 sale lines), Weekly Report (8 weeks, live formulas, and a weekly revenue chart), Top Products (top 5, live formulas), and Method (install steps and how the report works). The Weekly Report and Top Products sheets hold 97 formulas between them. None of the report numbers is a typed value.

**The findings outputs.** `outputs/weekly_report.md` is the short report on the sample: headline numbers, five findings, and the weekly table. `outputs/weekly_summary.json` holds the same figures in machine-readable form. `data/processed/weekly_summary.csv` holds the 8-week table as a CSV. All three are written by `src/analyze.py` from the raw file. Nothing in them is typed by hand.

**The checks.** `src/checks.py` runs 63 checks over the raw data, the JSON, the weekly CSV, the SQL, the workbook, and the Apps Script file. All 63 pass on the sample. Section 9 lists what they cover.

Headline numbers from the sample, all recomputed from the raw file:

- Total revenue PKR 570,445 across 295 sale lines and 1,590 units.
- Average week PKR 71,306. Best week: week 5, from 5 October 2026, at PKR 86,875. Worst week: week 1 at PKR 61,465.
- Growth from week 1 to week 8: +4.12%, from PKR 61,465 to PKR 64,000.
- Biggest category: Groceries, PKR 178,235, which is 31.24% of revenue. Dairy is close behind at PKR 164,130.
- Top product: Desi Ghee 1kg, PKR 97,150 across 67 units.
- Weekend lines carry more units: Friday-to-Sunday lines average 36.0% more units than weekday lines.

`PACKAGE-NOTE.md` describes how I sell this as a service, with three tiers. That file is about the offer, not the build, so I only mention it here and in the file list.

What this project does not deliver is just as clear. It does not clean a messy source file. It does not connect to a live point-of-sale system. It does not build a dashboard. Section 12 covers these limits in full.

## 4. Data

The data file is `data/raw/daily_sales_SAMPLE.csv`. It is in this repo. It holds 295 SAMPLE sale lines for the fictional shop DailyNeeds Mart, dated 7 September to 1 November 2026. That is 8 full Monday-start weeks, 56 days, and every one of the 56 days has lines, between 4 and 7 lines a day.

I generated the file with `src/generate_data.py`. The script uses seed 20261112. Re-running it reproduces the identical CSV. I confirmed this in a clean copy of the project: the regenerated file matched the repo file byte for byte. Anyone can regenerate the data and get the same numbers I report here.

The generator is built to behave the way a small general store behaves, so the report has a realistic shape to find:

- 25 products in 6 categories, each with a fixed price. Prices run from PKR 90 (Dishwash Bar) to PKR 1,450 (Desi Ghee 1kg). Groceries has 6 products, Dairy, Bakery, Household, and Beverages have 4 each, and Personal Care has 3.
- Each day gets 4 to 7 sale lines. The product on each line is picked at random from the 25.
- Quantity starts as a random 1 to 8 units. Friday, Saturday, and Sunday lines are multiplied by 1.35. Each week adds 2% growth. The result is rounded, with a minimum of 1.
- The amount is always quantity times the fixed unit price.

I state the generator's shape openly for a reason. The weekend lift and the slow growth are planted. The report then finds them. On a real client's file, the pattern will be whatever their data says, and the same script will report it. The automation is the product. The pattern in the sample is illustrative, not evidence about any real shop.

The CSV has 8 columns:

| Column | Meaning |
|---|---|
| `date` | Sale day, `yyyy-mm-dd`. |
| `week_no` | Week number, 1 to 8. Week 1 starts 2026-09-07. |
| `week_start` | The Monday of the sale's week, `yyyy-mm-dd`. This is the report's key. |
| `product` | One of 25 products. Price is fixed per product. |
| `category` | One of 6: Groceries, Dairy, Bakery, Household, Beverages, Personal Care. |
| `qty` | Units sold on the line. Always above zero. |
| `unit_price_pkr` | Fixed price per product, in PKR. |
| `amount_pkr` | Line total. Always exactly `qty` × `unit_price_pkr`. |

One data fact needs stating plainly. A "line" is not an order and not a customer. There is no order id and no customer column. The same product can appear on two lines on the same day, and in this sample that happens for 20 product-and-day pairs. So the data can answer revenue questions. It cannot answer basket or customer questions, and the report does not pretend it can.

`data/README.md` holds the same data dictionary plus the known quirks. Two quirks matter. Week 5 is a spike, not a trend break: it totals PKR 86,875, up 30.94% on week 4, and that is the generator's noise, not a planted event. And the measured growth, +4.12% from week 1 to week 8, is far below the planted 2% a week, because weekly noise swamps the trend at this size. The script reports the measured growth, never the planted one. That is the honest behaviour I want on a real file too.

For a real client, I replace this CSV with their daily sales in the same 8 columns, pasted into the RawData sheet. The script does not care where the rows came from. It cares that the columns are in the right places, as section 12 explains.

## 5. Architecture / pipeline

The project has two halves. The client half runs in Google Sheets. The proof half runs in Python and SQL, and exists so every number can be checked outside Sheets.

```text
CLIENT HALF (in the client's Google Sheet)

  RawData sheet ──▶ buildWeeklyReport() ──▶ Weekly Report sheet
  (pasted rows)          │                   (live SUMIFS)
                         └────────────────▶ Top Products sheet
                                             (live SUMIF)
  Monday trigger ──▶ buildWeeklyReport()   (automatic rebuild)
  Menu action    ──▶ emailWeeklySummary()  (headlines by email)

PROOF HALF (in this repo)

  src/generate_data.py ──▶ data/raw/daily_sales_SAMPLE.csv
                                  │
              ┌───────────────────┼────────────────────┐
              ▼                   ▼                    ▼
       src/analyze.py     src/build_sqlite.py   src/build_workbook.py
              │                   │                    │
              ▼                   ▼                    ▼
       weekly_summary.csv   sales.db (local)    weekly_report_SAMPLE.xlsx
       weekly_summary.json  + sql/ queries      (97 live formulas)
       weekly_report.md
                                  │
                           src/checks.py ──▶ 63 pass/fail checks
```

**Step 1: generate.** `src/generate_data.py` writes the SAMPLE CSV and prints the line count, days, weeks, and total. It is only needed to reproduce the sample. A real client's file takes its place.

**Step 2: analyse.** `src/analyze.py` reads the raw CSV and recomputes every headline number: weekly totals, week-on-week growth, category totals, top products, and the weekend lift. It writes the weekly summary CSV, the JSON summary, and the findings report.

**Step 3: load.** `src/build_sqlite.py` loads the raw CSV into a SQLite database using `sql/schema.sql`. The database file itself is not in the repo, because it rebuilds from the script and the CSV. Section 6 describes the tables.

**Step 4: build the workbook.** `src/build_workbook.py` reads the raw CSV and the JSON summary, and writes the Excel demo: raw rows as values, report sheets as live formulas, plus a chart and a Method sheet.

**Step 5: check.** `src/checks.py` recomputes the expected values from the raw CSV and verifies the outputs, the SQL result, the workbook, and the Apps Script file against them. It exits with a failure code if any check fails.

One design point runs through the whole project. The weekly table is computed three independent ways — Apps Script formulas, workbook formulas, and SQL — and the checks compare them. A mistake in any one path shows up as a failure instead of shipping quietly.

## 6. Database design

The database is small on purpose. It is a star-lite design: one fact table of sale lines, one dimension table of products. The schema is in `sql/schema.sql`, and `src/build_sqlite.py` loads it.

**`dim_product`** — one row per product, 25 rows in the sample.

| Column | Type | Notes |
|---|---|---|
| `product` | TEXT | Primary key. |
| `category` | TEXT | Not null. Each product belongs to exactly one category. |

**`fact_daily_sales`** — one row per sale line, 295 rows in the sample.

| Column | Type | Notes |
|---|---|---|
| `sale_id` | INTEGER | Primary key, autoincrement. |
| `sale_date` | TEXT | Not null, `yyyy-mm-dd`. |
| `week_no` | INTEGER | Not null, 1 to 8 in the sample. |
| `week_start` | TEXT | Not null, the Monday, `yyyy-mm-dd`. |
| `product` | TEXT | Not null, references `dim_product(product)`. |
| `qty` | INTEGER | Not null, check `qty > 0`. |
| `unit_price_pkr` | INTEGER | Not null, check above zero. |
| `amount_pkr` | INTEGER | Not null, check `amount_pkr = qty * unit_price_pkr`. |

An index, `idx_sales_week`, sits on `(week_start, product)`, because the weekly report groups by week and joins to product.

Three design choices are worth naming:

- **Category lives only in the dimension.** The fact table does not repeat the category on every line. The SQL joins to `dim_product` to get it. The CSV and the RawData sheet do carry category on each row, because that is how a client's export arrives, and the SUMIFS formulas need it there. The database is the cleaned-up form of the same data.
- **The amount check is in the schema.** `amount_pkr = qty * unit_price_pkr` is a CHECK constraint, so a bad line cannot enter the table at all. The same rule is checked in Python over the CSV.
- **Dates are text in `yyyy-mm-dd` form.** In that format, text order and calendar order are the same, so grouping and sorting by week work without date functions. The Apps Script uses the same text form for the same reason.

I verified the local database directly: 25 products, 295 sale lines, PKR 570,445 total, 1,590 units. The `.db` file is not in the GitHub repo. It is rebuildable from `src/build_sqlite.py` and the raw CSV, so it stays out, the same rule I use across this portfolio. The `.gitignore` file also excludes `*.db`.

## 7. Transformation & analysis logic

This section lists every calculation, so the logic can be checked against the raw file.

### The weekly table

The report has one row per week. Weeks are Monday-start, and the key is `week_start`. Each row holds:

- **Lines**: how many sale lines fall in the week. In Sheets and Excel this is `COUNTIF` over the `week_start` column. In SQL it is `COUNT(*)`.
- **One column per category**: the week's revenue in that category. In Sheets and Excel this is `SUMIFS` over the amount column, matched on week and category. In SQL it is a conditional sum, `SUM(CASE WHEN category = ... THEN amount_pkr ELSE 0 END)`, one per category.
- **Total**: the sum of the six category columns. It is deliberately not a separate sum over the raw rows. If a category were missing from the list, the total would miss it too, and the checks comparing against the raw total would fail. That is a safety property, and section 12 states the other side of it.
- **Week-on-week growth**: this week's total divided by last week's total, minus 1. Week 1 shows a dash. In SQL the same figure comes from the `LAG()` window function over the weekly totals.
- **Top category**: the category with the highest revenue that week. In Sheets and Excel this is `INDEX` plus `MATCH` over the category row. In Python it is the maximum of the week's category totals.

The 8 weekly totals, recomputed from the raw file, are: 61,465; 64,975; 71,045; 66,345; 86,875; 75,215; 80,525; and 64,000. They sum to PKR 570,445.

### The Apps Script functions

`apps_script/weekly_report_automation.gs` defines seven functions:

- `onOpen()` adds the "Weekly Report" menu when the spreadsheet opens.
- `setupSheets()` creates the RawData, Weekly Report, and Top Products sheets if they are missing. A new RawData sheet gets the 8 headers and a frozen header row.
- `buildWeeklyReport()` is the core. It reads the distinct `week_start` values from RawData, sorts them, clears the Weekly Report sheet, and writes one row per week with the formulas above, plus a TOTAL row. It then calls `buildTopProducts()`. If RawData is empty, it shows an alert and stops.
- `buildTopProducts()` lists every distinct product, writes live `SUMIF` formulas for units and revenue, sorts by revenue, and deletes all but the top 5 rows.
- `emailWeeklySummary()` reads the latest week row and the TOTAL row from the built report, and emails the week total, the growth, the top category, and the all-weeks total to `OWNER_EMAIL`.
- `createWeeklyTrigger()` removes any existing trigger for this script, then installs a time trigger that runs `buildWeeklyReport()` on Mondays at the 08:00 hour.
- `deleteWeeklyTrigger()` removes the trigger.

Two details in the script came from real Sheets behaviour, and both are commented in the file:

- **Week starts are normalised to text before sorting.** Pasted dates arrive as real Date values in one sheet and as text in another. Date objects cannot be de-duplicated by identity, and a plain sort would order them by weekday name, not by calendar. So `toISODate()` converts every value to `yyyy-mm-dd` text first. The distinct-week list is then correct on any paste.
- **The email date is parsed as local midnight.** A bare `new Date('yyyy-mm-dd')` means UTC midnight, so in a timezone west of UTC the email would name the previous day. `parseISODate()` appends `T00:00:00` so the formatted date is the week start in every timezone.

The two settings a client edits sit in a CONFIG block at the top of the file: `OWNER_EMAIL` and the `CATEGORIES` list. The sheet names are constants below them.

### The Python analysis

`src/analyze.py` computes the same weekly table in Python, plus three figures the sheet does not show:

- **Category totals and shares** across all 8 weeks: Groceries PKR 178,235 (31.24%), Dairy PKR 164,130 (28.77%), Household PKR 81,710 (14.32%), Beverages PKR 64,680 (11.34%), Personal Care PKR 41,910 (7.35%), Bakery PKR 39,780 (6.97%). The rounded shares sum to 99.99%.
- **Top 5 products** by revenue: Desi Ghee 1kg PKR 97,150 (67 units), Atta 10kg PKR 57,500 (50 units), Tea 500g PKR 41,800 (44 units), Surf Excel 1kg PKR 38,280 (66 units), Basmati Rice 1kg PKR 36,960 (88 units). Together they earn PKR 271,690, which is 47.6% of revenue, from 315 units.
- **Weekend lift**: Friday-to-Sunday lines average 6.36 units (795 units over 125 lines). Weekday lines average 4.68 units (795 units over 170 lines). The ratio gives the 36.0% lift. Weekend lines also bring PKR 280,110, which is 49.1% of revenue, from 42.4% of the lines.

Average week is the grand total divided by 8, rounded: PKR 71,306. Overall growth is week 8 against week 1: (64,000 − 61,465) / 61,465 = +4.12%.

### What I deliberately did not do

I did not add profit or margin. The data has selling prices only, no cost prices, so a margin figure would be invented. I did not add customer or basket analysis, because there is no order or customer column. I did not add forecasting. Eight weeks of one shop cannot support a forecast, and the report does not pretend it can.

## 8. Outputs

The project produces these outputs. All of them except the database file are in this repo.

**`outputs/weekly_report_SAMPLE.xlsx`** — the Excel demo, 21,595 bytes in the repo copy. Four sheets. RawData holds the 295 lines as values, rows 2 to 296. Weekly Report holds the 8 week rows, a TOTAL row, 87 formulas, and a column chart of weekly revenue. Top Products holds the top 5 with 10 formulas. Method explains the install and the logic in six short entries. The report formulas point at RawData rows 2 to 296, the rows that exist in the sample.

**`outputs/weekly_report.md`** — the findings report. Headline, five findings, the weekly table with growth and top category per week, and a short section on what the Apps Script does. Written by `src/analyze.py`.

**`outputs/weekly_summary.json`** — the machine-readable summary: shop, period, weeks, lines, days, total and average revenue, best and worst week, first and last week, overall growth, category totals, top category, weekend lift, top 5 products, and the full per-week detail including each week's category split.

**`data/processed/weekly_summary.csv`** — the 8-week table as a CSV, 13 columns: week number, week start, lines, quantity, total, week-on-week growth (blank for week 1), top category, and one revenue column per category. The six category columns sum to the total on every row.

**`data/processed/sales.db`** — the SQLite database. This file is local only. It is not in the GitHub repo. `python3 src/build_sqlite.py` rebuilds it from the raw CSV.

**In the client's sheet**, the outputs are the Weekly Report and Top Products sheets the script builds, and the optional email. Those live in the client's spreadsheet, not in this repo.

## 9. Data-quality checks

`src/checks.py` holds 63 checks. I ran it on the sample and all 63 pass. The expected values are recomputed from the raw CSV inside the script, then compared against the outputs. If the data changes, the checks fail loudly instead of silently disagreeing with the report.

The checks fall into six groups.

**The raw file (9 checks):** 295 rows; dates span 2026-09-07 to 2026-11-01; 56 distinct days; 8 distinct weeks; every row's `week_no` matches its `week_start`; `amount_pkr = qty × unit_price_pkr` on every row, re-read from the file; exactly the 6 known categories; 25 distinct products; grand total PKR 570,445.

**Weekly recompute in Python (11 checks):** week 1 is PKR 61,465; week 5 is PKR 86,875 and is the best; week 8 is PKR 64,000; weekly totals sum to the grand total; category totals sum to the grand total; Groceries is PKR 178,235; Dairy is PKR 164,130; top category is Groceries; top product is Desi Ghee 1kg at PKR 97,150; weekend lift is 36.0%.

**The JSON and weekly CSV (11 checks):** the JSON total, line count, best week, worst week, growth of 4.12%, weekend lift, top-5 product order, and top product revenue all match the recompute; the weekly CSV has 8 rows; its totals match the recompute week by week; week 5 has a growth value.

**The SQL (3 checks):** the script builds an in-memory database from the same schema and the same CSV, runs `sql/weekly_aggregation.sql`, and confirms 8 rows come back, the weekly totals match the Python recompute, and week 1 Groceries matches at PKR 19,545.

**The workbook (14 checks):** the four sheet names in order; RawData has 296 rows including the header; the RawData amount column sums to PKR 570,445; the Weekly Report TOTAL row is where it should be; sample cells hold the right formulas — a COUNTIF for lines, a SUMIFS for Groceries, the total summing its category row, the growth formula, the week-1 dash; a chart exists; Top Products starts with Desi Ghee 1kg, holds a SUMIF formula, and has 5 products; the Method sheet mentions Apps Script.

**The Apps Script file (15 checks):** all seven functions are defined; the file uses SUMIFS and COUNTIF; it installs a Monday trigger; it emails through MailApp; it lists all 6 categories; the `OWNER_EMAIL` placeholder is present; week starts are normalised to ISO text before de-duplication; the email week date is parsed as local midnight, not UTC.

Beyond the script, I verified a few things by hand for this document. The category totals and the top-5 figures sum and share correctly against the grand total. The weekend and weekday unit averages reproduce the 36.0% lift. The local database holds 25 products and 295 lines totalling PKR 570,445. I also rebuilt the whole project from a clean copy with no database and no workbook — generate, analyse, load, build, check — and all 63 checks passed there too. The regenerated CSV, weekly summary CSV, JSON, and findings report matched the repo copies byte for byte. The rebuilt workbook is the same size; its bytes differ, which is normal for the Excel file format.

What the checks do not cover, I should state. They pin the SAMPLE's expected values, so on a real client's file they fail by design until the expected numbers are updated. The Apps Script checks read the `.gs` file as text; they do not run it inside Google Sheets. The workbook checks read formula text and the RawData values; they do not calculate the formulas. And the SQL checks compare the weekly totals and one category cell, not every cell of the SQL table.

## 10. How to run / reproduce

From a fresh clone of this repo, five steps reproduce the sample and verify it:

1. Clone the repo and move into its folder: `git clone https://github.com/mhkh-stock/p16-google-sheets-automation` then `cd p16-google-sheets-automation`.
2. Install the pinned dependency: `pip install -r requirements.txt` (openpyxl 3.1.2, verified with Python 3.12). The workbook is already in the repo, so the checks can run straight after this step.
3. Rebuild the outputs from the raw CSV: `python3 src/analyze.py`, then `python3 src/build_sqlite.py`, then `python3 src/build_workbook.py`. The middle step creates the database file, which is not in the repo.
4. Run the checks: `python3 src/checks.py`. Expect "63/63 checks passed".
5. Open `outputs/weekly_report_SAMPLE.xlsx`. The Weekly Report sheet shows the 8 weeks and the TOTAL row, and every report number is a formula over RawData.

One optional path, outside those five steps: to regenerate the SAMPLE data itself, run `python3 src/generate_data.py` before step 3. Seed 20261112 makes the CSV identical to the one in the repo.

Installing in Google Sheets is a manual step, because the script must live in the client's own spreadsheet:

1. Paste the daily sales into a sheet named `RawData`, with the 8 headers in order: date, week_no, week_start, product, category, qty, unit_price_pkr, amount_pkr.
2. Open Extensions, then Apps Script. Paste in `apps_script/weekly_report_automation.gs`. Save.
3. Reload the sheet. A "Weekly Report" menu appears.
4. Run Weekly Report, then Build weekly report. The Weekly Report and Top Products sheets are built.
5. Optionally set `OWNER_EMAIL` in the CONFIG block, install the Monday trigger from the menu, and send a test email summary. The first email run asks for a one-time authorisation.

For a real client, the changes are: their rows in RawData, their email in `OWNER_EMAIL`, and their categories in the `CATEGORIES` list if they differ from the sample six. The Python side is my proof tooling; the client only ever touches the sheet and the menu.

## 11. Results

These results describe the SAMPLE data. They show what the report surfaces. They are not claims about any real shop, and the generator planted the weekend lift and the slow growth, as section 4 states openly.

**The shop grew a little, unevenly.** Week 8 is 4.12% above week 1, PKR 64,000 against PKR 61,465. But the path is noisy: week 5 jumps 30.94% to PKR 86,875, week 6 falls 13.42%, week 8 falls 20.52%. An owner reading only the first and last week would miss how much the weeks swing. The week-on-week column exists for exactly this.

**Two categories carry the shop.** Groceries and Dairy together earn PKR 342,365, which is 60.01% of revenue. The other four categories share the rest, none above 14.32%. The top category also alternates: Groceries leads weeks 1, 3, 4, and 5; Dairy leads weeks 2, 6, 7, and 8. A stock decision based on one week would flip back and forth. The 8-week view is steadier.

**A short product list earns half the money.** The top 5 of 25 products earn PKR 271,690, 47.6% of revenue. Desi Ghee 1kg alone is PKR 97,150, 17.0% of revenue, on 67 units at the highest price in the shop. The owner lesson the report supports is simple: never run out of the top few. The data cannot say whether those products are profitable, because there are no cost prices. I do not claim it can.

**Weekends do half the work.** Friday-to-Sunday lines are 125 of 295 lines, 42.4%, but they bring 49.1% of revenue, because each weekend line carries 36.0% more units. If this were a real shop, weekend stock and staffing would be the first conversation.

**The automation held up.** All 63 checks pass. A clean rebuild reproduces the data, the summaries, and the workbook. The weekly totals agree across Python, SQL, and the workbook formulas, and the Apps Script writes the same formulas into Sheets.

If this were a real client's report, my reading would be: protect stock of the top 5 products, staff the weekend properly, watch Dairy, which led the last three weeks, and let the Monday trigger keep the table current so the conversation happens every week, not once.

## 12. Limitations & honest notes

I keep this section blunt. A client should know the edges before paying, not after.

- **SAMPLE data only.** DailyNeeds Mart is fictional. The 295 lines are generated, seed 20261112, with a weekend lift and weekly growth built into the generator. The findings show the automation working. They are not evidence about any real shop.
- **New rows need a re-run.** The report formulas point at the RawData rows that exist when the report is built. In the sample workbook that is rows 2 to 296. Pasting new rows below that range does not extend the formulas, and a new week does not add its own row. The fix is one click, or the Monday trigger: re-running the build re-reads the data and rewrites the report. But the sheet does not update itself between runs, and I will not claim it does.
- **The trigger rebuilds; it does not email.** The Monday trigger runs `buildWeeklyReport()` only. The email is a separate menu action. An owner who wants both needs the email sent by hand, or a second trigger, which this version does not install.
- **The email reads the built report.** `emailWeeklySummary()` does not rebuild first. If new rows were pasted and the report was not rebuilt, the email sends the old latest week. The safe order is build, then email. The Monday trigger keeps the report fresh, which covers the normal weekly rhythm.
- **Categories are a fixed list.** The six categories are written into the Apps Script CONFIG, the Python scripts, the SQL columns, and the checks. A client with different categories needs the list edited in the script before install. Worse, a category present in the data but missing from the list is silently left out of the category columns and the Total, while its lines still count in the Lines column. On the sample the checks catch this, because the category totals must sum to the grand total. In a client's sheet, nothing checks it. The list must match the data.
- **Columns are read by position.** The script expects the 8 columns in the sample order. It does not check the headers. A client's export with columns in a different order would produce wrong numbers without an error. Matching the column order at install is part of the setup.
- **The workbook Top Products ranking is fixed at build time.** The five product names come from the JSON summary. Their units and revenue are live formulas, but if the data changes enough to change the ranking, the names do not update until the workbook is rebuilt. The Apps Script version does re-rank on every run, because it rebuilds the list from the data.
- **Some text is sample-specific.** The email subject and body name DailyNeeds Mart. The findings report and the JSON name the sample shop and period. `src/analyze.py` also has the shop, the period, 8 weeks, and 56 days written into it, and divides by 8 for the average week. On a real order I update these. The weekly maths itself is general.
- **The Apps Script is checked as text, not run in Sheets.** The 15 script checks confirm the functions and key lines exist. They cannot prove the script runs in a live spreadsheet, and this repo contains no live Sheets test. The install steps in section 10 are the manual verification.
- **No cost, customer, or order data.** Revenue only. No margin, no basket, no repeat-customer view. Those need data this file does not carry.
- **Checks pin the sample.** The expected values in `src/checks.py` are the sample's numbers. They must be updated before the checks mean anything on client data. The workbook must also exist before the checks run; it is in the repo, and step 3 of section 10 rebuilds it.
- **The database file is not in the repo.** `data/processed/sales.db` rebuilds from the script. A fresh clone has the schema and the loader, not the database.

None of these limits break the core promise. The owner pastes rows, and the weekly table, the top products, and the headlines build themselves from those rows, every Monday, with no re-typing. The limits mark where this project ends and a bigger engagement would begin.

## 13. File structure

Every file below is in this repo on GitHub, except `data/processed/sales.db`, which I mark clearly. I checked the repo contents directly before writing this list. The Excel workbook is in the repo. The database file is not.

```text
p16-google-sheets-automation/
├── README.md                    Project summary and verified numbers
├── DOCUMENTATION.md             This document
├── PACKAGE-NOTE.md              Service tiers and what is not included
├── LICENSE                      Licence file
├── requirements.txt             openpyxl 3.1.2, pinned
├── .gitignore                   Python, database, and OS temp rules
├── apps_script/
│   └── weekly_report_automation.gs
│                                The deliverable: menu, weekly report,
│                                top products, email, Monday trigger
├── data/
│   ├── README.md                Data dictionary and known quirks
│   ├── raw/
│   │   └── daily_sales_SAMPLE.csv
│   │                            295 SAMPLE sale lines, 8 weeks
│   └── processed/
│       ├── weekly_summary.csv   8-week table, one row per week
│       └── sales.db             SQLite database — LOCAL ONLY,
│                                not in the repo, rebuildable
├── outputs/
│   ├── weekly_report_SAMPLE.xlsx
│   │                            Excel demo: 4 sheets, 97 formulas,
│   │                            weekly revenue chart
│   ├── weekly_report.md         Findings report on the sample
│   └── weekly_summary.json      Machine-readable KPIs and detail
├── sql/
│   ├── schema.sql               dim_product + fact_daily_sales
│   └── weekly_aggregation.sql   The weekly report as one SQL query
└── src/
    ├── generate_data.py         Writes the SAMPLE CSV, seed 20261112
    ├── analyze.py               Recomputes every headline number,
    │                            writes the CSV, JSON, and report
    ├── build_sqlite.py          Loads the CSV into SQLite
    ├── build_workbook.py        Builds the Excel demo workbook
    └── checks.py                63 checks over data, SQL, workbook,
                                 and the Apps Script file
```

How the files connect, in one line each:

- `generate_data.py` writes the raw CSV. Nothing else writes raw data.
- `analyze.py` reads the raw CSV and writes the weekly CSV, the JSON, and the findings report.
- `build_sqlite.py` reads the raw CSV and the schema, and writes the local database.
- `build_workbook.py` reads the raw CSV and the JSON, and writes the Excel demo.
- The `.gs` file stands alone. It reads only the RawData sheet in the client's spreadsheet and writes the report sheets there.
- `checks.py` reads everything and writes nothing. It is the guard on all of it.
- `README.md` is the short version of this document. I left it untouched when adding this file.

That is the whole project. Daily rows in, a weekly report out, the same logic in Sheets, Excel, and SQL, and a checks script keeping every number honest.
