"""Create the sample workbook and the two example dashboard specs.

The workbook is the monthly sales file of a made-up FMCG distributor,
Saraswati Consumer Distributors Pvt Ltd, for two financial years
(April 2024 to March 2026): 4 regions, 12 branches, 5 product categories and
3 sales channels, with units, revenue, cost and the revenue target for every
branch, category, channel and month (4,320 rows).

Patterns planted on purpose, so the dashboards have something to show:
    - a festive peak in October and November, and a summer peak for Beverages
    - E-commerce grows about 55% a year while General Trade is almost flat
    - every region roughly meets target, except East in FY 2025-26: it was
      given a 15% stretch target while its sales were slowing (most in Patna,
      least in Kolkata), so it misses
    - Packaged Foods cost creeps up in FY 2025-26, squeezing its gross margin

Problems planted on purpose, so the build log has something to report:
    - 3 rows have the text "TBC" instead of a revenue figure
    - 2 rows have a blank month
    - 4 rows have a blank units figure

A fixed random seed makes every run produce the same file.

Usage:
    python make_sample_data.py

Author : Swaminathan Narayanan
Repo   : https://github.com/Swami529796/excel-to-html-dashboard
"""
from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd

HERE = Path(__file__).parent
WORKBOOK = HERE / "data" / "sales_monthly.xlsx"
SEED = 2024

BRANCHES = {
    "North": ["Delhi", "Lucknow", "Chandigarh"],
    "South": ["Chennai", "Bengaluru", "Kochi"],
    "East": ["Kolkata", "Bhubaneswar", "Patna"],
    "West": ["Mumbai", "Ahmedabad", "Pune"],
}
# category: (monthly revenue per branch and channel in Rs, average price per unit, cost ratio)
CATEGORIES = {
    "Personal Care": (420_000, 145, 0.74),
    "Home Care": (360_000, 180, 0.77),
    "Packaged Foods": (510_000, 95, 0.79),
    "Beverages": (300_000, 60, 0.72),
    "Health & Wellness": (240_000, 310, 0.66),
}
# channel: (share of the base, yearly growth)
CHANNELS = {"General Trade": (1.00, 0.02), "Modern Trade": (0.55, 0.09), "E-commerce": (0.25, 0.55)}
EAST_DRAG = {"Kolkata": 0.99, "Bhubaneswar": 0.96, "Patna": 0.92}   # yearly slowdown, worst in Patna
BRANCH_SIZE = {"Delhi": 1.4, "Mumbai": 1.5, "Bengaluru": 1.3, "Chennai": 1.1, "Kolkata": 1.0, "Pune": 0.9,
               "Ahmedabad": 0.9, "Lucknow": 0.7, "Chandigarh": 0.6, "Kochi": 0.6, "Bhubaneswar": 0.5, "Patna": 0.5}


def season(month: int, category: str) -> float:
    factor = {10: 1.22, 11: 1.28, 12: 1.05, 1: 0.95, 2: 0.92}.get(month, 1.0)   # festive season
    if category == "Beverages":
        factor *= {4: 1.30, 5: 1.45, 6: 1.30, 7: 0.90, 12: 0.80, 1: 0.78}.get(month, 1.0)
    return factor


def make_sales(rng: np.random.Generator) -> pd.DataFrame:
    months = pd.date_range("2024-04-01", "2026-03-01", freq="MS")
    rows = []
    for i, month in enumerate(months):
        years = i / 12                                   # time since the start, for growth
        fy26 = i >= 12
        for region, branches in BRANCHES.items():
            for branch in branches:
                for category, (base, price, cost_ratio) in CATEGORIES.items():
                    for channel, (share, growth) in CHANNELS.items():
                        expected = base * BRANCH_SIZE[branch] * share * season(month.month, category)
                        expected *= (1 + growth) ** years
                        expected *= EAST_DRAG.get(branch, 1.0) ** years   # East slows; the plan did not expect it
                        revenue = expected * rng.normal(1, 0.07)
                        ratio = cost_ratio + (0.05 * years if category == "Packaged Foods" and fy26 else 0)
                        cost = revenue * min(ratio * rng.normal(1, 0.015), 0.97)
                        # the plan: the expected level without East's slowdown, plus a stretch
                        # uplift of 15% for East in FY 2025-26 (the target East goes on to miss)
                        plan = 1.15 if (region == "East" and fy26) else 0.99
                        target = base * BRANCH_SIZE[branch] * share * season(month.month, category)
                        target *= (1 + growth) ** years * plan
                        rows.append({
                            "Month": month, "Region": region, "Branch": branch, "Category": category,
                            "Channel": channel, "Units": int(round(revenue / (price * rng.normal(1, 0.03)))),
                            "Revenue": round(revenue, 2), "Cost": round(cost, 2),
                            "Target Revenue": round(target / 1000) * 1000,
                        })
    sales = pd.DataFrame(rows).astype({"Revenue": object, "Units": object, "Month": object})

    # planted data problems (the build log must report every one of them)
    picks = rng.choice(len(sales), size=9, replace=False)
    sales.loc[picks[:3], "Revenue"] = "TBC"
    sales.loc[picks[3:5], "Month"] = None
    sales.loc[picks[5:9], "Units"] = None
    return sales


SALES_SPEC = """\
# Monthly sales dashboard for the leadership team.
# Paths are relative to this spec file.
title: Saraswati Consumer Distributors - Sales Dashboard
subtitle: Monthly secondary sales, all regions. Figures in Rs.

data:
  file: ../data/sales_monthly.xlsx
  sheet: Sales
  date_column: Month
  date_grain: month            # day, week, month or quarter
  columns:                     # optional: force a type (date, number or text)
    Revenue: number
    Units: number
    Cost: number

calculated:                    # column arithmetic only: + - * / ( ) and numbers
  Gross Profit: Revenue - Cost
  Target Gap: Revenue - `Target Revenue`

filters:
  date_range: true
  default_periods: 12          # open on the latest 12 months
  dropdowns: [Region, Category, Channel]

kpis:
  - label: Revenue
    value: Revenue
    agg: sum
    format: inr_crore
    compare: previous_year
  - label: Gross margin
    value: Gross Profit
    agg: ratio
    per: Revenue
    format: percent
    compare: previous_year
  - label: Target achievement
    value: Revenue
    agg: ratio
    per: Target Revenue
    format: percent
    compare: previous_period
  - label: Units sold
    value: Units
    agg: sum
    format: number
    compare: previous_year
  - label: Revenue vs target
    value: Revenue
    agg: sum
    format: inr_crore
    target: Target Revenue

charts:
  - type: line
    title: Revenue and target by month
    value: Revenue
    agg: sum
    format: inr_lakh
    also: [Target Revenue]     # extra lines on the same axes
  - type: stacked_bar
    title: Revenue by channel
    group_by: Month
    color: Channel
    value: Revenue
    format: inr_lakh
  - type: bar
    title: Gross margin by category
    group_by: Category
    value: Gross Profit
    agg: ratio
    per: Revenue
    format: percent
    sort: value_desc
  - type: donut
    title: Revenue share by region
    group_by: Region
    value: Revenue
    format: inr_crore
  - type: scatter
    title: Branch revenue vs target achievement
    group_by: Branch
    x: {value: Revenue, agg: sum, format: inr_crore, label: Revenue}
    y: {value: Revenue, agg: ratio, per: Target Revenue, format: percent, label: Target achievement}
  - type: table
    title: Top 8 branches
    group_by: [Branch, Region]
    top_n: 8
    sort: value_desc
    columns:
      - {label: Revenue, value: Revenue, agg: sum, format: inr_lakh}
      - {label: Target, value: Target Revenue, agg: sum, format: inr_lakh}
      - {label: Achievement, value: Revenue, agg: ratio, per: Target Revenue, format: percent}
      - {label: Margin, value: Gross Profit, agg: ratio, per: Revenue, format: percent}

output:
  file: ../output/sales_dashboard.html
  max_size_mb: 6
"""

REGIONAL_SPEC = """\
# One file per regional manager: only that region's rows are embedded,
# so the file can be emailed without sharing other regions' numbers.
title: East Region - Manager Dashboard
subtitle: Branch performance against target. Figures in Rs.

data:
  file: ../data/sales_monthly.xlsx
  sheet: Sales
  date_column: Month
  date_grain: quarter
  keep_only:
    Region: [East]

calculated:
  Gross Profit: Revenue - Cost
  Target Gap: Revenue - `Target Revenue`

filters:
  date_range: true
  default_periods: 4           # open on the latest 4 quarters
  dropdowns: [Branch, Channel]

kpis:
  - label: Revenue
    value: Revenue
    agg: sum
    format: inr_crore
    target: Target Revenue
  - label: Revenue minus target
    value: Target Gap
    agg: sum
    format: inr_auto
  - label: Gross margin
    value: Gross Profit
    agg: ratio
    per: Revenue
    format: percent
    compare: previous_year
  - label: Units sold
    value: Units
    agg: sum
    format: number
    compare: previous_period

charts:
  - type: bar
    title: Revenue against target by branch
    group_by: Branch
    value: Revenue
    agg: ratio
    per: Target Revenue
    format: percent
    sort: value_asc
  - type: line
    title: Quarterly revenue by channel
    value: Revenue
    color: Channel
    format: inr_lakh
  - type: bar
    title: Target gap by category
    group_by: Category
    value: Target Gap
    format: inr_lakh
    orientation: h
    sort: value_asc
  - type: table
    title: Branch and category detail
    group_by: [Branch, Category]
    sort: value_asc
    top_n: 15
    columns:
      - {label: Target gap, value: Target Gap, agg: sum, format: inr_lakh}
      - {label: Revenue, value: Revenue, agg: sum, format: inr_lakh}
      - {label: Achievement, value: Revenue, agg: ratio, per: Target Revenue, format: percent}

output:
  file: ../output/east_region_dashboard.html
"""


def main() -> None:
    rng = np.random.default_rng(SEED)
    sales = make_sales(rng)
    WORKBOOK.parent.mkdir(exist_ok=True)
    notes = pd.DataFrame({"Note": [
        "Made-up data for Saraswati Consumer Distributors Pvt Ltd (not a real company).",
        "One row per month, branch, category and channel. Amounts in Rs.",
        "Created by make_sample_data.py with a fixed random seed.",
    ]})
    with pd.ExcelWriter(WORKBOOK, engine="openpyxl") as writer:
        sales.to_excel(writer, sheet_name="Sales", index=False)
        notes.to_excel(writer, sheet_name="Notes", index=False)
    specs = HERE / "specs"
    specs.mkdir(exist_ok=True)
    (specs / "sales_dashboard.yaml").write_text(SALES_SPEC, encoding="utf-8")
    (specs / "east_region_dashboard.yaml").write_text(REGIONAL_SPEC, encoding="utf-8")
    print(f"Wrote {WORKBOOK.relative_to(HERE)} ({len(sales):,} rows, {WORKBOOK.stat().st_size / 1024:.0f} KB)")
    print("Wrote specs/sales_dashboard.yaml and specs/east_region_dashboard.yaml")


if __name__ == "__main__":
    main()
