# Excel to HTML Dashboard Generator (Python + Plotly)

Turns any Excel or CSV file, plus a short YAML description of what to show, into **one self-contained HTML file**: KPI cards, charts and filters that work in the browser. The file carries its own chart library and data, so it can be emailed, saved on a shared drive or opened offline. The person reading it needs no server, no login and no Python. With no spec at all, an auto mode looks at the file and builds a sensible default dashboard.

![Python](https://img.shields.io/badge/Python-3776AB?style=flat&logo=python&logoColor=white)
![pandas](https://img.shields.io/badge/pandas-150458?style=flat&logo=pandas&logoColor=white)
![Plotly](https://img.shields.io/badge/Plotly.js-3F4F75?style=flat&logo=plotly&logoColor=white)
![YAML](https://img.shields.io/badge/YAML-spec-CB171E?style=flat&logo=yaml&logoColor=white)
![Tests](https://img.shields.io/badge/tests-9%20passing-brightgreen?style=flat)
![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg?style=flat)

---

## The Problem

Every month someone in the sales or finance team rebuilds the same management dashboard by hand: refresh the pivot tables, redo the charts, paste them into PowerPoint, email screenshots. It takes most of a day, and the result is frozen:

- a regional manager cannot pick their own region or month range; they ask for another version
- the screenshots are out of date the moment they are sent
- sending the whole workbook shares every region's numbers with everyone

My [Flask sales dashboard](https://github.com/Swami529796/sales-dashboard-flask) solves the filtering, but it needs a running server that someone has to host and keep alive. Many teams cannot do that, and a server does not help the director reading email on a phone in a car.

## The Solution

```bash
python build_dashboard.py --spec specs/sales_dashboard.yaml
```

A spec is a short YAML file that says what to show (an excerpt of `specs/sales_dashboard.yaml`):

```yaml
data:
  file: ../data/sales_monthly.xlsx
  sheet: Sales
  date_column: Month
  date_grain: month
calculated:
  Gross Profit: Revenue - Cost
filters:
  date_range: true
  default_periods: 12          # open on the latest 12 months
  dropdowns: [Region, Category, Channel]
kpis:
  - label: Gross margin
    value: Gross Profit
    agg: ratio
    per: Revenue
    format: percent
    compare: previous_year
charts:
  - type: donut
    title: Revenue share by region
    group_by: Region
    value: Revenue
    format: inr_crore
```

```mermaid
flowchart LR
    A[Excel or CSV] --> C{Spec checked<br>against the columns}
    B[YAML spec<br>or auto mode] --> C
    C -->|problems| X[Every problem listed,<br>nothing built]
    C -->|OK| D[Prepare: types, calculated<br>columns, bad rows reported]
    D --> E[Pre-aggregate in Python<br>period x filter values]
    E --> F[One HTML file<br>Plotly.js + data + script inline]
    E --> G[Build log]
    E --> H[PNG preview<br>matplotlib]
```

Step by step:

1. **Read and check.** The spec is checked against the real columns before anything is built. Every problem is listed at once, with a suggestion where a name is close.
2. **Prepare.** Types are applied, calculated columns are added, and every cell or row that cannot be used is reported in the build log with a reason. Nothing disappears silently.
3. **Pre-aggregate.** Python adds the rows up to one row per period and filter value, keeping a sum and a count for each number column. That is enough for the browser to rebuild any sum, average or ratio for any filter choice, without shipping the raw rows.
4. **Write one HTML file.** Plotly.js (the chart library), the CSS, the data (as JSON) and a small hand-written script go inline. The script applies the filters and redraws every card and chart.
5. **Report.** File size (with a warning above a limit), the KPI values, and optionally a PNG preview and a browser screenshot.

## Sample Run

The sample is the monthly sales file of a made-up FMCG distributor, Saraswati Consumer Distributors Pvt Ltd: April 2024 to March 2026, 4 regions, 12 branches, 5 categories, 3 channels, 4,320 rows. A few problems are planted in it on purpose.

**Build log** (`output/sales_dashboard_build_log.txt`):

```
Source: sales_monthly.xlsx (sheet Sales), 4,320 rows, 9 columns
Revenue: 3 value(s) are not numbers ('TBC') and are treated as blank
Calculated column 'Gross Profit' = Revenue - Cost
Calculated column 'Target Gap' = Revenue - `Target Revenue`
Month: 2 row(s) have a blank or unreadable date and are left out (source rows 567, 2399)
Revenue: 3 blank value(s) in total are left out of sums and averages
Units: 4 blank value(s) in total are left out of sums and averages
Rows used: 4,318; periods: 24 (Apr 2024 to Mar 2026)
Pre-aggregated to 4,318 rows x 8 measures (dimensions: Region, Category, Channel, Branch)
HTML: sales_dashboard.html, 3.71 MB (chart library 3.48 MB, data 218 KB)
KPI Revenue: Rs 53.18 Cr (+12.4% vs last year)
KPI Gross margin: 23.4% (-2.0 pts vs last year)
KPI Target achievement: 97.4% (-3.2 pts vs previous period)
KPI Units sold: 46,85,691 (+12.3% vs last year)
KPI Revenue vs target: Rs 53.18 Cr (97.4% of target (Rs 54.60 Cr))
Built in 5.8 sec
```

The three "TBC" revenue cells and the two rows with no month are named, not dropped quietly. The source row numbers match the Excel rows, so someone can go and fix them.

**What this says:** FY 2025-26 revenue grew 12.4% but gross margin fell 2 points. Filtering the dashboard by category shows where: Packaged Foods margin fell from 21.0% to 13.7% as its costs rose. By channel, E-commerce grew from Rs 7.70 Cr to Rs 11.90 Cr (+55%) while General Trade grew 1.3%. Overall target achievement of 97.4% hides one weak region: East reached 82.9% of its target against about 101% for the other three.

This is the HTML file itself, opened in Microsoft Edge (a headless screenshot taken by `--screenshot`):

![Dashboard opened in a browser](images/sales_dashboard_screenshot.png)

The same view as a static PNG, drawn with matplotlib from the same numbers (`--preview`), is useful for the body of an email:

![Static preview of the sales dashboard](images/sales_dashboard_preview.png)

### One file per audience

`specs/east_region_dashboard.yaml` uses `keep_only: {Region: [East]}`, so **only East's rows are embedded** in the file. It can be sent to the East regional manager without sharing other regions' figures (a test checks that no other branch name is in the file).

```
keep_only: kept 1,080 of 4,320 rows where Region is East
Rows used: 1,080; periods: 8 (Apr-Jun 2024 to Jan-Mar 2026)
Pre-aggregated to 360 rows x 10 measures (dimensions: Branch, Channel, Category)
HTML: east_region_dashboard.html, 3.52 MB (chart library 3.48 MB, data 24 KB)
KPI Revenue: Rs 9.29 Cr (82.9% of target (Rs 11.21 Cr))
KPI Revenue minus target: -Rs 1.91 Cr
KPI Gross margin: 23.4% (-2.0 pts vs last year)
KPI Units sold: 8,21,781 (+9.3% vs previous period)
```

![East region preview](images/east_region_preview.png)

**What this says:** all three East branches miss target, Patna most (77.4%), then Bhubaneswar (82.3%) and Kolkata (85.9%). In rupees the biggest gap is Packaged Foods (Rs 52.08 L short), which is also the category losing margin across the company.

### A spec with mistakes

Four deliberate mistakes in a copy of the sales spec (a typo in a filter, an aggregation that does not exist, a chart pointing at a calculated column that was never defined, and an attempt to run code inside a calculated column):

```
sales_dashboard_broken: the spec has 4 problem(s); nothing was built.
  - calculated 'Bonus': '__import__('os').system('del *')' uses a function call; only column names, numbers, + - * / and brackets are allowed
  - filters.dropdowns: 'Categry' is not a column in Sales or a calculated column (did you mean 'Category'?)
  - kpis[4] 'Units sold': aggregation 'total' must be one of sum, mean, count, min, max, ratio
  - charts[3] 'Gross margin by category': 'Net Margin' is not a column in Sales or a calculated column
```

### Auto mode (no spec)

```bash
python build_dashboard.py --data data/sales_monthly.xlsx --write-spec output/sales_monthly_auto.yaml
```

```
KPI Rows: 2,159 (+0.0% vs previous period)
KPI Revenue: Rs 53.18 Cr (+12.4% vs previous period)
KPI Cost: Rs 40.76 Cr (+15.4% vs previous period)
KPI Target Revenue: Rs 54.60 Cr (+16.0% vs previous period)
KPI Units: 46,85,691 (+12.3% vs previous period)
```

It found the date column, used the money columns as KPIs, turned Region, Branch, Category and Channel into dropdowns, and wrote its spec to a YAML file that can be edited and built with `--spec`. The rules it follows:

| Column looks like | Auto mode makes it |
|---|---|
| Dates (a date type, or text where 90%+ of values read as dates) | The trend axis and a From/To filter. Grain: day if the data spans up to 92 days, month up to 6 years, quarter beyond |
| Numbers | KPI cards (up to 4, money columns first). Summed, or averaged if the name says rate, price, %, average, margin, score, age or days |
| Numbers that are IDs (name ends in id, code, no, year, phone...; or a run 1001, 1002, ...) | Ignored |
| Text with 2 to 25 different values | Dropdown filters (up to 4) and charts: a donut for the first one with 6 values or fewer, bars for the rest |
| Text with more than 25 values (customer, product) | A "Top 10" table |
| Money words in the name (revenue, sales, amount, cost, profit, value, price, bill...) | Rs format, switching to lakh or crore by size |

The dashboard opens on the latest half of the date range, so every KPI has an earlier period of the same length to compare with. A row count KPI is always added. A test runs auto mode on a clinic-visits file it has never seen.

## What It Handles

| Need | How |
|---|---|
| KPI cards | sum, mean, count, min, max, or a **ratio of two sums** (margin %, target achievement) |
| Comparisons | previous period of the same length, same period last year, or a target (a column or a fixed number); the change turns green or red (`higher_is_better: false` flips it for costs) |
| No history to compare with | Shows "n/a" instead of inventing a comparison |
| Indian number formats | `inr` (Rs 1,23,45,679), `inr_lakh` (Rs 12.35 L), `inr_crore` (Rs 53.18 Cr), `inr_auto`, `number`, `decimal`, `percent` |
| Charts | line (with extra lines or one line per value), bar (vertical or horizontal), stacked bar, pie, donut, scatter, table; each with `group_by`, `top_n` and `sort` |
| Filters | From/To period and dropdowns; every card and chart updates in the browser |
| Calculated columns | Column arithmetic only (see below) |
| Sensitive data | `keep_only` embeds only the rows a reader should see |
| Bad cells and rows | Counted and reported with a reason and, for dates, the Excel row numbers |
| Phone screens | Responsive layout: two KPI cards per row, one chart per row, tables scroll inside their card |
| File size | Reported on every build; a warning above `max_size_mb` (default 6 MB) |

**Calculated columns are safe by design.** An expression is parsed with Python's own parser and every piece is checked against an allow-list: column names, numbers, `+ - * /` and brackets. Function calls, attributes, comparisons, `**` and text are rejected with a message, so a spec can never run code. Names with spaces go in backticks: `` Revenue - `Target Revenue` ``. Division by zero gives a blank, not infinity.

**Why ratios are a separate aggregation.** An average of row-level margin percentages is not the margin. `agg: ratio` with `per:` adds up both columns for the current selection and then divides, which is what a finance team expects.

## How to Use

```bash
pip install -r requirements.txt
```

Create the sample workbook and the two example specs:

```bash
python make_sample_data.py
```

Build the sales dashboard (the default spec):

```bash
python build_dashboard.py
```

Build every spec in a folder, one HTML file each:

```bash
python build_dashboard.py --spec specs/*.yaml
```

Check a spec without building anything:

```bash
python build_dashboard.py --check --spec specs/east_region_dashboard.yaml
```

Your own file with no spec (auto mode), saving the spec it made so you can edit it:

```bash
python build_dashboard.py --data my_sales.csv --write-spec my_sales.yaml
```

Also save a static PNG preview and a browser screenshot (needs Edge or Chrome installed):

```bash
python build_dashboard.py --preview images/sales_dashboard_preview.png --screenshot images/sales_dashboard_screenshot.png
```

Run the tests:

```bash
python -m pytest -q
```

| Option | Default | Description |
|---|---|---|
| `--spec` | `specs/sales_dashboard.yaml` | One or more YAML specs (wildcards work); one HTML file per spec |
| `--data` | none | An Excel or CSV file for auto mode |
| `--sheet` | first sheet | Sheet to read with `--data` |
| `--out` | the spec's `output.file`, else `output/<spec name>.html` | Where to write the HTML (one spec only) |
| `--max-size-mb` | `6` (or the spec's `output.max_size_mb`) | Warn when the file is larger |
| `--write-spec` | none | Auto mode: save the generated spec as YAML |
| `--preview` | none | Save a PNG of the default view (matplotlib) |
| `--screenshot` | none | Save a screenshot of the HTML using headless Edge or Chrome |
| `--check` | off | Validate only |

**Spec reference.** Top level: `title`, `subtitle`, `data` (`file`, `sheet`, `date_column`, `date_grain`: day, week, month or quarter, `columns` to force a type, `keep_only`), `calculated`, `filters` (`date_range`, `default_periods`, `dropdowns`), `kpis`, `charts`, `output` (`file`, `max_size_mb`). Paths are relative to the spec file. The two specs in `specs/` use every chart type and every comparison.

## About the Data and the Limits

- **The sample data is made up.** `make_sample_data.py` creates it with a fixed seed. The company, branches and figures are made up; the patterns (festive peak, E-commerce growth, East missing a stretch target, Packaged Foods cost pressure) were planted so the dashboards have something to show.
- **The file is about 3.5 MB even for a small dataset.** Almost all of it is Plotly.js (3.48 MB), embedded so the file works offline. Data is the small part: 24 KB for the East file, 218 KB for the company file.
- **Pre-aggregation only helps when the filters are coarser than the data.** The East file went from 1,080 rows to 360. The company file did not shrink (4,318 rows to 4,318) because its table and scatter group by Branch, and Branch x Category x Channel x Month is already the grain of the source. A file with daily transactions would shrink a lot; one with many high-detail dropdowns will not.
- **Only what the dashboard uses is embedded,** but anyone who opens the file can read that data (for example with the browser's developer tools). Use `keep_only` and separate files when readers must not see each other's numbers; this is not access control.
- **Averages and ratios are exact for any filter** (sums and counts are carried through), but a median or a distinct count cannot be rebuilt from pre-added numbers, so they are not offered.
- **The browser script and the Python code compute the numbers separately.** A test opens the file in headless Edge and checks that every KPI card shows exactly what Python computed. It is skipped on a machine without Edge or Chrome.
- **Screenshots:** headless Edge has a minimum window width of about 500 pixels, so the phone layout was checked by loading the file in a 375-pixel frame rather than with `--screenshot`.

## Project Structure

```
excel-to-html-dashboard/
├── build_dashboard.py            # validate, prepare, pre-aggregate, write HTML, preview, screenshot
├── make_sample_data.py           # sample workbook and the two example specs (fixed seed)
├── templates/
│   ├── dashboard.html.j2         # page layout
│   ├── dashboard.css             # styles, including the phone layout
│   └── dashboard.js              # the filters and redraw logic that runs in the browser
├── specs/
│   ├── sales_dashboard.yaml      # company dashboard: every chart type
│   └── east_region_dashboard.yaml  # one region only, quarterly, against target
├── data/
│   └── sales_monthly.xlsx        # 4,320 rows of made-up monthly sales
├── tests/
│   └── test_dashboard.py         # 9 tests
├── images/                       # README images, produced by the script
├── requirements.txt
├── LICENSE
└── README.md
```

## Roadmap

- [ ] A drill-down: click a bar to set the matching dropdown
- [ ] Use the smaller Plotly "basic" bundle when only basic chart types are used, to bring files under 1.5 MB
- [ ] A scheduled job that rebuilds every spec when the workbook changes and emails each file to its owner

---

**Author:** [Swaminathan Narayanan](https://www.linkedin.com/in/swaminathan-narayanan-9781a7154/): Data Analytics | Excel & VBA Automation | Python | SQL | Power BI
