# How to Build the CapEx Budget-vs-Actual Report

A general guide to rebuild the report from scratch and to run it every month.
It works with Excel for Windows and Excel for Mac (Microsoft 365 or Excel 2021 and later).

For the detailed build log with all reconciliations, see [step-by-step.md](step-by-step.md).

---

## Contents
1. [Overview](#1-overview)
2. [Prerequisites](#2-prerequisites)
3. [Generate and profile the data](#3-generate-and-profile-the-data)
4. [Load and clean the data with Power Query](#4-load-and-clean-the-data-with-power-query)
5. [Budget-vs-actual analysis](#5-budget-vs-actual-analysis)
6. [Year-end forecast](#6-year-end-forecast)
7. [Dashboard](#7-dashboard)
8. [Monthly update process](#8-monthly-update-process)
9. [How to read the report](#9-how-to-read-the-report)
10. [Quality checks](#10-quality-checks)

---

## 1. Overview

```
data/raw/                     Power Query                    Excel sheets
─────────────                 ─────────────                  ────────────────
projects.csv        ───────►  projects       ─┐
budget_2026.csv     ───────►  budget         ─┼─► bva_monthly ─► analysis ─► forecast ─► dashboard
actuals/*.csv       ───────►  actuals_clean  ─┘
(one file per month)
```

| Layer | Purpose |
|-------|---------|
| **Raw data** | Monthly ERP exports, budget and project master data. Never edited by hand. |
| **Power Query** | Combines, cleans and joins the data. Refreshes with one click. |
| **Analysis sheets** | Year-to-date comparison and forecast per project, using formulas. |
| **Dashboard** | Management view. Only displays results, does not calculate. |

**Design principles**
- One source of truth: every number on the dashboard can be traced back to a raw file.
- One input cell: the closed month is entered once and drives all calculations.
- Nothing disappears silently: bookings without a project are flagged, not deleted.
- Every step has a control total.

---

## 2. Prerequisites

| Tool | Needed for |
|------|-----------|
| Excel with Power Query (Get Data) and dynamic arrays (`XLOOKUP`, `UNIQUE`, `SORTBY`, `FILTER`) | the report |
| Python 3 | generating the sample data |
| pandas (`pip install -r requirements.txt`) | optional data profiling |

Set up a virtual environment (optional, recommended):

```bash
python3 -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

---

## 3. Generate and profile the data

```bash
python src/generate_data.py
```

This creates 50 fictitious investment projects, a monthly budget for 2026 and ten monthly
actuals exports (January to October). The exports contain typical ERP issues on purpose:
semicolon delimiter, decimal comma, inconsistent project IDs, missing project IDs and
duplicate bookings.

Profile one export before cleaning it:

```bash
python src/data_overview.py
```

Profiling answers four questions: Are all fields filled? Are keys consistent?
Are there duplicates? Are data types correct? The answers define the cleaning steps.

---

## 4. Load and clean the data with Power Query

All queries are stored as text in [`src/powerquery/`](../src/powerquery/).

### 4.1 Create a query from M code
1. **Data → Get Data → Blank Query**
2. Open the **Advanced Editor**, paste the code from the `.pq` file, click **Done**.
3. Rename the query exactly as the file name (e.g. `actuals_clean`), because other queries
   refer to it by name.

Create the queries in this order:

| # | Query | File | Load to sheet |
|---|-------|------|---------------|
| 1 | `DataPath` | `DataPath.pq` | no (parameter) |
| 2 | `actuals_clean` | `actuals_clean.pq` | yes |
| 3 | `projects` | `projects.pq` | yes |
| 4 | `budget` | `budget.pq` | yes |
| 5 | `bva_monthly` | `bva_monthly.pq` | yes |

### 4.2 Set the data path
`DataPath` is a parameter that holds the folder `data/raw/` of your local copy.
Replace the placeholder with your own path (it must end with a path separator).
All other queries build their file paths from it, for example
`Folder.Files(DataPath & "actuals")`.

If Excel asks for permission or credentials for a local file, choose access to the
project folder.

### 4.3 What the cleaning does (`actuals_clean`)

| Step | Action | Issue solved |
|------|--------|--------------|
| Combine | read every CSV in `actuals/` and stack the rows | one file per month |
| Keep file name | column `source_file` | audit trail |
| Clean IDs | trim, upper case, empty → null | inconsistent and missing IDs |
| Data types | date and number with locale `de-DE` | date as text, decimal comma |
| Remove duplicates | one row per `document_no` | double bookings |
| Flag | `is_unassigned` = TRUE when no project | costs stay visible |
| Month key | `month` = `yyyy-MM` | join to budget |

Budget and project files use a comma delimiter and a decimal point, so they are typed with
locale `en-US`. Always set the locale to match the source system.

### 4.4 Combine budget and actuals (`bva_monthly`)
Budget has one row per project and month, actuals have many bookings. Both are brought to
the same grain with **append and group**:

1. Budget rows get `actual_eur = 0`, actual rows get `budget_eur = 0`.
2. Both tables are appended.
3. The result is grouped by `project_id` and `month` and summed.
4. Project attributes (program, owner, status) are joined from `projects`.
5. `month_no` (1–12) is added for year-to-date filters.

Unlike a merge, this keeps every row: actuals without budget and bookings without a project
(as `UNASSIGNED`) remain in the result.

---

## 5. Budget-vs-actual analysis

Create the sheet `analysis`.

| Cell | Content |
|------|---------|
| `B1` | closed month, e.g. `10` |
| `B2` | tolerance, e.g. `10%` |

Headers in row 4, formulas in row 5. Each formula is entered **once** and spills down
(`A5#` refers to the whole spilled range).

> Formulas are shown with commas. Excel with German or other European regional settings uses
> semicolons (`;`) as argument separator.

| Column | Header | Formula |
|--------|--------|---------|
| A | `project_id` | `=SORT(UNIQUE(bva_monthly[project_id]))` |
| B | `program` | `=XLOOKUP(A5#, projects[project_id], projects[program], "Unassigned")` |
| C | `budget_ytd` | `=SUMIFS(bva_monthly[budget_eur], bva_monthly[project_id], A5#, bva_monthly[month_no], "<="&$B$1)` |
| D | `actual_ytd` | `=SUMIFS(bva_monthly[actual_eur], bva_monthly[project_id], A5#, bva_monthly[month_no], "<="&$B$1)` |
| E | `variance` | `=D5#-C5#` |
| F | `variance_pct` | `=IF(C5#=0, "", E5#/C5#)` |
| G | `status` | `=IF(C5#=0, "No budget", IF(E5#/C5#>$B$2, "Overrun", IF(E5#/C5#<-$B$2, "Underrun", "On plan")))` |
| H | `project_status` | `=XLOOKUP(A5#, projects[project_id], projects[status], "–")` |

**Conventions**
- Variance = actual − budget. Positive means overspend.
- Compare **year-to-date** budget with year-to-date actuals, never the full-year budget
  with partial actuals.
- Use structured references (`projects[program]`) instead of column letters (`C:C`), so the
  formulas stay correct when Power Query adds or moves columns.

Format `variance_pct` as percent and colour `status` with conditional formatting
(*Highlight Cells Rules → Text that Contains*).

---

## 6. Year-end forecast

Create the sheet `forecast`. `B1` links to the closed month: `=analysis!B1`.

**Method: forecast "10+2"** (10 months actual + 2 months forecast)

```
forecast_fy = actual_ytd + (average actual of the last 3 months × remaining project months)
```

| Column | Header | Formula |
|--------|--------|---------|
| A | `project_id` | `=analysis!A5#` |
| B | `program` | `=XLOOKUP(A5#, projects[project_id], projects[program], "Unassigned")` |
| C | `project_status` | `=XLOOKUP(A5#, projects[project_id], projects[status], "–")` |
| D | `budget_fy` | `=SUMIFS(bva_monthly[budget_eur], bva_monthly[project_id], A5#)` |
| E | `actual_ytd` | `=analysis!D5#` |
| F | `run_rate_l3m` | `=SUMIFS(bva_monthly[actual_eur], bva_monthly[project_id], A5#, bva_monthly[month_no], ">"&$B$1-3, bva_monthly[month_no], "<="&$B$1)/3` |
| G | `end_month` | `=XLOOKUP(A5#, projects[project_id], projects[end_month], 0)` |
| H | `months_left` | `=IF(G5#>$B$1, G5#-$B$1, 0)` |
| I | `forecast_fy` | `=E5#+F5#*H5#` |
| J | `variance_fy` | `=I5#-D5#` |
| K | `variance_fy_pct` | `=IF(D5#=0, "", J5#/D5#)` |

Use `IF` instead of `MAX` in `months_left`: `MAX` returns one value for the whole array,
`IF` calculates row by row.

---

## 7. Dashboard

### 7.1 Data sheet
Create a sheet `dashboard_data`. Charts and KPI tiles read from here, so the dashboard
itself contains no calculations.

**KPIs**

| Label | Formula |
|-------|---------|
| Budget FY | `=SUM(forecast!D5#)` |
| Actual YTD | `=SUM(forecast!E5#)` |
| Forecast FY | `=SUM(forecast!I5#)` |
| Variance FY | Forecast FY − Budget FY |
| Variance FY % | Variance FY / Budget FY |

**Variance bridge (waterfall)**

| Label | Formula |
|-------|---------|
| Budget FY26 | Budget FY |
| Not started | `=SUMIFS(forecast!J5#, forecast!C5#, "Planned")` |
| On hold | `=SUMIFS(forecast!J5#, forecast!C5#, "On hold")` |
| Delays | `=SUMIFS(forecast!J5#, forecast!C5#, "In progress", forecast!J5#, "<0")` |
| Overruns | `=SUMIFS(forecast!J5#, forecast!C5#, "In progress", forecast!J5#, ">0")` |
| Unassigned | `=SUMIFS(forecast!J5#, forecast!A5#, "UNASSIGNED")` |
| Forecast FY26 (10+2) | Forecast FY |
| **Check** | `=ROUND(Budget + SUM(steps) − Forecast, 2)` → must be **0** |

**Top 5 overruns**

| Column | Formula |
|--------|---------|
| Project | `=INDEX(SORTBY(FILTER(forecast!A5#, forecast!A5#<>"UNASSIGNED"), FILTER(forecast!J5#, forecast!A5#<>"UNASSIGNED"), -1), SEQUENCE(5))` |
| Program | `=XLOOKUP(<project>#, projects[project_id], projects[program], "Unassigned")` |
| Variance | `=XLOOKUP(<project>#, forecast!A5#, forecast!J5#)` |

**Budget vs. forecast by program**

| Column | Formula |
|--------|---------|
| Program | `=SORTBY(UNIQUE(projects[program]), SUMIFS(bva_monthly[budget_eur], bva_monthly[program], UNIQUE(projects[program])), -1)` |
| Budget FY26 | `=SUMIFS(bva_monthly[budget_eur], bva_monthly[program], <program>#)` |
| Forecast FY26 | `=SUMIFS(forecast!I5:I55, forecast!B5:B55, <program>#)` |

### 7.2 Layout

```
┌──────────────────────────────────────────────────────────────┐
│ CapEx Report FY26 · Forecast 10+2 · Status: October 2026      │  title bar
├──────────────┬──────────────┬──────────────┬─────────────────┤
│ Budget FY26  │ Actual YTD   │ Forecast FY26│ Variance        │  KPI tiles
├──────────────┴──────────────┼──────────────┴─────────────────┤
│ Waterfall: budget → forecast│ Top 5 overruns                  │
│                             ├─────────────────────────────────┤
│                             │ Budget vs. forecast by program  │
├─────────────────────────────┴─────────────────────────────────┤
│ Footnote: method and data source                              │
└──────────────────────────────────────────────────────────────┘
```

### 7.3 Formatting rules

| Element | Rule |
|---------|------|
| Grid | equal column widths; snap charts to cell borders (hold **Alt** / **Option** while dragging) |
| Units | `m€` for KPIs and charts, `k€` for project tables |
| Number formats | m€: `#,##0.0,, "m€"` · k€: `+#,##0, "k€";-#,##0, "k€"` (each trailing comma divides by 1,000). With European settings: `#.##0,0.. "m€"` and `+#.##0. "k€";-#.##0. "k€"` |
| Colours | dark blue = totals, grey = delays (neutral), red = risk |
| Chart titles | state the message, not the content, e.g. *"Forecast 8.3 m€ below budget – mainly delays, but 2.5 m€ at risk"* |
| Clutter | remove gridlines, legends that add no information, and value axes when data labels are shown |
| Sheet | hide gridlines and headings (**View**) |

**Waterfall chart:** select the bridge table → **Insert → Waterfall**. Set the first and
last bar as total (*Format Data Point → Set as total*).

**Top 5 data bars:** put the bar in its own column (`=<variance>#`) and set the
conditional formatting rule to *Show Bar Only*, so bars do not cover the numbers.

---

## 8. Monthly update process

When the next month is closed (example: November):

1. Save the new ERP export as `data/raw/actuals/actuals_2026_11.csv`.
2. Change the closed month in `analysis!B1` to `11`.
3. **Data → Refresh All.**
4. Run the quality checks below.
5. Update the dashboard title and footnote (status month, forecast 11+1).
6. Review the largest variances with the project owners and document overrides.

No formula needs to be changed.

---

## 9. How to read the report

| Question | Where | Example (October 2026) |
|----------|-------|------------------------|
| Where are we today? | KPI *Actual YTD* | 23.7 m€ spent, 71 % of the annual budget |
| Where will we land? | KPI *Forecast* | 25.1 m€ expected by 31 December |
| Why the difference? | Waterfall | −8.3 m€, mainly not started and delayed projects |
| What needs action? | red bars, Top 5 | 2.0 m€ overruns, 0.5 m€ unassigned costs |
| Which programs? | program chart | IT Infrastructure furthest behind plan (−64 %) |

**An underrun is not a saving.** Projects that have not started or are delayed will
probably need the money later. Report them as timing differences and check carry-over to
the next year. Only stopped or descoped projects create real savings.

**Net figures hide details.** The total underrun of 8.3 m€ hides 2.0 m€ of overruns.
Always show the largest individual variances, not only the total.

**Limitations of the forecast**
- A run rate extends the past. A project that starts next month is forecast at 0.
- The calculated forecast is a starting point. For unusual projects, the project owner's
  estimate replaces it (management override).

---

## 10. Quality checks

Run these checks after every refresh.

| Check | How | Expected (sample data) |
|-------|-----|------------------------|
| Rows after cleaning | row count `actuals_clean` | 709 |
| Total actuals | sum `actuals_clean[amount_eur]` = Actual YTD | 23,708,238.14 |
| Unassigned bookings | count `is_unassigned = TRUE` | 21 |
| Budget total | sum `budget[budget_eur]` ≈ sum `projects[budget_total_eur]` | 33,386,000.10 vs. 33,386,000.00 (rounding) |
| Rows `bva_monthly` | budget rows + `UNASSIGNED` months | 609 |
| Projects in `analysis` | 50 projects + `UNASSIGNED` | 51 |
| Waterfall | check cell | 0 |
| Pivot tables | no filter on `UNASSIGNED` | totals equal Actual YTD |
