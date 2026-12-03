# Build Log: CapEx Budget-vs-Actual Model

This log documents how the project was built, including findings and reconciliations at
every step. It was built with Excel 2021 for Mac, so some notes are Mac-specific.

For a general, platform-independent guide, see [how-to-build.md](how-to-build.md).

| Step | What | Status |
|------|------|--------|
| 1 | Generate synthetic data (Python) | ✅ done |
| 2 | Import and clean actuals with Power Query | ✅ done |
| 3 | Build the data model (projects, budget, actuals) | ✅ done |
| 4 | Budget-vs-actual analysis and variance logic | ✅ done |
| 5 | Forecast (year-end estimate) | ✅ done |
| 6 | Management dashboard | ✅ done |

---

## Step 1: Generate synthetic data

### Why synthetic data?
Real company data is confidential. A generator script creates realistic but fictitious
data and makes the project fully reproducible: the same seed always produces the same numbers.

### What the script creates

| File | Content | Rows |
|------|---------|------|
| `data/raw/projects.csv` | Master data: 50 investment projects with program, cost center, CapEx type, owner, status, duration and total budget | 50 |
| `data/raw/budget_2026.csv` | Monthly budget per project (Jan–Dec 2026), total budget spread evenly over the active months | 600 |
| `data/raw/actuals/actuals_2026_MM.csv` | One ERP export per closed month (Jan–Oct), one row per booking | ~720 |

**Programs:** Network Rollout, IT Infrastructure, Data Center, Engineering Tools, Facilities

**Spend behaviour per project** (assigned randomly), so the analysis has something to find:

| Behaviour | Actual spend vs. monthly budget |
|-----------|---------------------------------|
| on plan | 85–110 % |
| overrun | 115–145 % |
| underrun | 45–80 % |
| delayed | 0–30 % |

Projects with status *Planned* have no actuals, and projects *On hold* stop spending after two months.

### Built-in data quality issues
The monthly exports imitate a typical German ERP download. These issues are added on purpose
and will be fixed in Power Query in Step 2:

| Issue | Example | Share |
|-------|---------|-------|
| Semicolon as delimiter | `2026-03-21;5100665;...` | all files |
| Decimal comma | `139888,05` | all amounts |
| Extra spaces and lower case in IDs | `"  p-2026-012 "` | ~8 % |
| Missing project ID | `;;` | ~3 % |
| Duplicate bookings | same document number twice | ~2 % |

### How to run it
Requires Python 3 (no extra packages).

```bash
python3 src/generate_data.py
```

Expected output:

```
projects: 50  |  budget rows: 600  |  actual bookings: 720 in 10 files
```

### How the script works (short)
1. `make_projects()` draws program, CapEx type, owner, status, start/end month and budget for each project.
2. `make_budget()` spreads each total budget evenly over the project's active months.
3. `make_actuals()` assigns each project a spend behaviour and creates 1–4 bookings per month.
4. `add_data_quality_issues()` adds decimal commas, messy IDs, gaps and duplicates.
5. `main()` writes everything to `data/raw/`.

To change the scenario, adjust the constants at the top (`SEED`, `N_PROJECTS`, `CLOSED_MONTHS`)
or the budget ranges in `PROGRAMS`.

### Data profiling (example: March 2026)
Before cleaning, the raw export was profiled with pandas to see which issues need fixing.

Script: `src/data_overview.py`

```bash
python src/data_overview.py
```

| Check | Result | Impact |
|-------|--------|--------|
| Rows | 60 | |
| Missing project ID | 2 rows | costs cannot be assigned to a project |
| Inconsistent IDs (spaces, lower case) | 6 rows | one project counted as two |
| Duplicate bookings | 2 rows (EUR 158,962.74) | actuals overstated |
| Date stored as text | yes | must be converted for monthly analysis |
| Amount with decimal comma | read correctly with `decimal=","` | without it, amounts would be text |

These findings define the cleaning steps in Power Query (Step 2).

---

## Step 2: Import and clean actuals with Power Query

### Goal
Combine all monthly ERP exports into one clean table that refreshes with one click
when a new month is added to `data/raw/actuals/`.

### Note for Excel for Mac 2021
The *Get Data* dialog has no "From Folder" button. The folder connector still works
when written in M:
**Data → Get Data (Power Query) → Blank query**, then paste the code.

The full query is stored in [`src/powerquery/actuals_clean.pq`](../src/powerquery/actuals_clean.pq),
so it can be reviewed on GitHub without opening Excel.

### Cleaning steps

| Applied step | What it does | Issue solved |
|--------------|--------------|--------------|
| `CsvOnly` | keeps `.csv` files only | protects against other files in the folder |
| `Parsed` | reads each file with `;` as delimiter | semicolon export |
| `Expanded` | stacks all bookings into one table | 10 files → 1 table |
| `RenamedFile` | keeps the file name as `source_file` | audit trail for every row |
| `CleanId`, `EmptyToNull` | trims spaces, upper case, empty → null | inconsistent and missing IDs |
| `Typed` | date and number types with locale `de-DE` | date as text, decimal comma |
| `NoDuplicates` | one row per document number | duplicate bookings |
| `Flagged` | adds `is_unassigned` (TRUE/FALSE) | missing IDs stay visible instead of being deleted |
| `AddMonth` | adds `month` as `yyyy-MM` | key for the budget comparison |

Bookings without a project are **flagged, not deleted**. Deleting them would silently
remove real costs from the report.

### Reconciliation
The result was checked against an independent calculation in Python (pandas):

| Check | Power Query | Python |
|-------|-------------|--------|
| Rows after cleaning | 709 | 709 |
| Duplicates removed | 11 | 11 |
| Unassigned bookings | 21 (EUR 525,542) | 21 (EUR 525,542.46) |
| Total actuals | EUR 23,708,238 | EUR 23,708,238.14 |

### Folder path
The folder path is stored in the parameter `DataPath` (see Step 3), so the
workbook works on any computer after changing one value.

---

## Step 3: Build the data model

### Goal
One table, `bva_monthly`, with budget and actuals side by side for every project and month.

```
projects       (50 projects: program, cost center, owner, ...)
budget         (project x month: planned)    ─┐
                                              ├─→ bva_monthly
actuals_clean  (bookings: actual)            ─┘
```

Excel for Mac has no Power Pivot data model, so the tables are combined in Power Query.

### Queries

| Query | Source | Notes |
|-------|--------|-------|
| `DataPath` | parameter | path to `data/raw/`, change after cloning |
| `projects` | `projects.csv` | comma-separated, decimal point → locale `en-US` |
| `budget` | `budget_2026.csv` | comma-separated, decimal point → locale `en-US` |
| `actuals_clean` | `actuals/*.csv` | see Step 2 |
| `bva_monthly` | the three queries above | budget vs. actual per project and month |

All M code is in [`src/powerquery/`](../src/powerquery/).

**Mac permission:** Excel for Mac asks for file access the first time
(*We could not evaluate this query due to invalid or missing credentials*).
Click **Configure connection** and grant access to the project folder.

### Method: append & group
Budget has one row per project and month; actuals have many bookings per project and month.
Both are brought to the same grain and appended, then summed:

```
budget:   P-001 | 2026-03 | budget 50,000 | actual      0
actuals:  P-001 | 2026-03 | budget      0 | actual 12,000
actuals:  P-001 | 2026-03 | budget      0 | actual 30,000
                       ↓ append, then group by project and month
result:   P-001 | 2026-03 | budget 50,000 | actual 42,000
```

Compared to a merge, no row can get lost: actuals without budget and bookings without
project (`UNASSIGNED`) stay in the result.

### Reconciliation

| Check | Result |
|-------|--------|
| `projects` | 50 rows, EUR 33,386,000.00 |
| `budget` | 600 rows, EUR 33,386,000.10 |
| `bva_monthly` | 609 rows = 600 budget rows + 9 `UNASSIGNED` rows |

The **EUR 0.10 difference** between project and monthly budget is rounding: each total budget
is divided by its number of months and rounded to cents.

The **9 extra rows** come from bookings without a project: 21 bookings in 9 different months
(Feb–Oct) give one `UNASSIGNED` row per month.

| Program | Budget (EUR) | Actual (EUR) |
|---------|-------------:|-------------:|
| Data Center | 7,941,000 | 6,460,400 |
| Engineering Tools | 1,345,000 | 1,000,529 |
| Facilities | 5,343,000 | 3,107,904 |
| IT Infrastructure | 4,016,000 | 1,317,636 |
| Network Rollout | 14,741,000 | 11,296,226 |
| Unassigned | – | 525,542 |
| **Total** | **33,386,000** | **23,708,238** |

Budget is the full year; actuals cover January to October.

---

## Step 4: Budget-vs-actual analysis

### Why year-to-date?
The budget covers 12 months, actuals only January to October. Comparing the full-year budget
with actuals would overstate the underrun by EUR 2.16 million.

| | Full-year budget (wrong) | Budget YTD Jan–Oct (correct) |
|---|---:|---:|
| Budget | 33.39 m | **31.23 m** |
| Actual | 23.71 m | 23.71 m |
| Variance | −9.68 m | **−7.52 m** |

### Sheet `analysis`
Settings: `B1` = closed month (10), `B2` = tolerance (10 %). Changing `B1` updates the whole sheet.

`month_no` was added in Power Query (`bva_monthly`) because text months like `"2026-10"`
cannot be filtered with `<=`.

Each formula is entered once in row 5 and spills down (dynamic arrays, `#` = whole spill range).
Formulas below use commas; with German regional settings Excel uses semicolons (`;`).

| Column | Formula |
|--------|---------|
| `project_id` | `=SORT(UNIQUE(bva_monthly[project_id]))` |
| `program` | `=XLOOKUP(A5#, projects[project_id], projects[program], "Unassigned")` |
| `budget_ytd` | `=SUMIFS(bva_monthly[budget_eur], bva_monthly[project_id], A5#, bva_monthly[month_no], "<="&$B$1)` |
| `actual_ytd` | `=SUMIFS(bva_monthly[actual_eur], bva_monthly[project_id], A5#, bva_monthly[month_no], "<="&$B$1)` |
| `variance` | `=D5#-C5#` (positive = overspend) |
| `variance_pct` | `=IF(C5#=0, "", E5#/C5#)` |
| `status` | `=IF(C5#=0, "No budget", IF(E5#/C5#>$B$2, "Overrun", IF(E5#/C5#<-$B$2, "Underrun", "On plan")))` |
| `project_status` | `=XLOOKUP(A5#, projects[project_id], projects[status], "–")` |

Structured references (`projects[program]`) are used instead of column letters (`C:C`),
so formulas stay correct if Power Query adds or moves columns.

Status colours are set with conditional formatting (*Text that contains*).

### Result

| Status | In progress | On hold | Planned | No project | Total |
|--------|---:|---:|---:|---:|---:|
| On plan | 15 | | | | 15 |
| Overrun | 8 | | | | 8 |
| Underrun | 15 | 2 | 10 | | 27 |
| No budget | | | | 1 (`UNASSIGNED`) | 1 |
| **Total** | 38 | 2 | 10 | 1 | **51** |

### Key insight: an underrun is not a saving
27 of 50 projects are below budget, but this is mostly **timing**, not savings:

| Project status | Projects | Budget YTD | Actual YTD | Variance |
|----------------|---:|---:|---:|---:|
| Planned (not started) | 10 | 4.63 m | 0.00 m | **−4.63 m** |
| On hold | 2 | 0.69 m | 0.23 m | −0.46 m |
| In progress | 15 | 9.13 m | 4.52 m | −4.61 m |

The 10 projects that have not started explain EUR 4.6 million of the underrun. This money is
likely needed later (delay), so it should not be reported as a saving or reallocated.

---

## Step 5: Year-end forecast

### Method: run rate of the last three months
```
forecast_fy = actual_ytd + (average actual Aug–Oct × remaining project months)
```
- The last three months reflect the current spending pace better than the year average.
- Remaining months are counted only until the project's `end_month`.
- Projects without spend (not started) get a forecast of 0, which makes budget that is
  likely to **slip into next year** visible.

### Sheet `forecast`
`B1` links to `analysis!B1`, so the closed month is maintained in one place only.

| Column | Formula |
|--------|---------|
| `project_id`, `program`, `project_status`, `actual_ytd` | linked from `analysis` (e.g. `=analysis!A5#`) |
| `budget_fy` | `=SUMIFS(bva_monthly[budget_eur], bva_monthly[project_id], A5#)` |
| `run_rate_l3m` | `=SUMIFS(bva_monthly[actual_eur], bva_monthly[project_id], A5#, bva_monthly[month_no], ">"&$B$1-3, bva_monthly[month_no], "<="&$B$1)/3` |
| `end_month` | `=XLOOKUP(A5#, projects[project_id], projects[end_month], 0)` |
| `months_left` | `=IF(G5#>$B$1, G5#-$B$1, 0)` |
| `forecast_fy` | `=E5#+F5#*H5#` |
| `variance_fy` | `=I5#-D5#` |
| `variance_fy_pct` | `=IF(D5#=0, "", J5#/D5#)` |

`IF` is used instead of `MAX` in `months_left`, because `MAX` would collapse the whole
array into one number instead of calculating row by row.

### Result

| Check | Value (EUR) |
|-------|------:|
| Budget full year | 33,386,000 |
| Actual YTD | 23,708,238 |
| **Forecast full year** | **25,068,412** |
| **Variance to budget** | **−8,317,588** |

### Variance bridge: what is behind −8.3 million?

| Driver | EUR | Assessment |
|--------|----:|------------|
| Planned, not started (10 projects) | −5,305,000 | delay, check carry-over to 2027 |
| On hold (2 projects) | −455,119 | saving only if the projects stay stopped |
| In progress, below budget (28 projects) | −5,073,024 | mostly delay |
| In progress, **above budget** (10 projects) | **+1,990,013** | **risk, action needed** |
| Unassigned bookings | **+525,542** | **clarify cost assignment** |
| **Total** | **−8,317,588** | |

The net underrun **hides** almost EUR 2 million of overruns. Largest overruns:
P-2026-009 (+596k), P-2026-030 (+464k), P-2026-028 (+203k).

**Message to the CFO:** we are EUR 8.3 million below budget, but this is mainly a delay,
not a saving. At the same time, 10 projects exceed their budget by EUR 2 million in total
and need action.

### Limitations
- A run rate only extends the past. A project that starts in November is forecast at 0.
- In practice the calculated forecast is the starting point; for unusual projects the
  project owner's estimate replaces it (management override).
- Pivot tables must include the `UNASSIGNED` row; filtering it out understates actuals
  by EUR 525,542.

---

## Step 6: Management dashboard

![Dashboard](../images/dashboard.png)

### Structure
- **`dashboard_data`**: helper tables (KPIs, variance bridge, top 5, programs). The
  dashboard only displays these values.
- **`dashboard`**: title bar, four KPI tiles, waterfall, top 5 overruns, program chart.

### Design decisions

| Decision | Reason |
|----------|--------|
| Waterfall from budget to forecast | answers one question: where will we land and why? |
| Actual YTD as KPI tile, not in the waterfall | "where are we today" and "where will we land" are different questions |
| Grey for delays, red for overruns and unassigned costs | colour carries the message: grey = timing, red = action needed |
| Chart titles state the finding | the reader sees the conclusion before the details |
| m€ for totals, k€ for projects | m€ is easier to read; k€ keeps differences between projects visible |
| Check cell in the bridge (must be 0) | proves that the bridge is complete |

### Reading the waterfall
The waterfall ends at the **full-year forecast (25.1 m€)**, not at actual YTD (23.7 m€).
The difference of 1.36 m€ is the expected spend for November and December:

```
33.4  budget FY26
-5.3  not started
-0.5  on hold
-5.1  delays
+2.0  overruns
+0.5  unassigned
=25.1 forecast FY26 (10+2)  = 23.7 actual Jan–Oct + 1.4 expected Nov–Dec
```

### Program view
| Program | Budget FY26 | Forecast FY26 | Variance |
|---------|---:|---:|---:|
| Network Rollout | 14.7 m€ | 11.9 m€ | −19 % |
| Data Center | 7.9 m€ | 6.8 m€ | −14 % |
| Facilities | 5.3 m€ | 3.4 m€ | −37 % |
| IT Infrastructure | 4.0 m€ | 1.4 m€ | **−64 %** |
| Engineering Tools | 1.3 m€ | 1.0 m€ | −24 % |

Network Rollout has the largest absolute gap, IT Infrastructure the largest relative gap.
