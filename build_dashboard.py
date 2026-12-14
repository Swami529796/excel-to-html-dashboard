"""Excel to HTML Dashboard: one self-contained, filterable HTML file from a spreadsheet and a short YAML spec.

The monthly management dashboard is usually rebuilt by hand: pivot tables,
charts, copy-paste into PowerPoint, screenshots by email. This script turns any
Excel or CSV file into ONE HTML file with KPI cards, charts and filters. The
file carries its own chart library and its data, so it can be emailed, put on
a shared drive or opened offline. The reader needs no server and no Python.

    1. Read the spec (or, with no spec, inspect the file and write a default one)
    2. Read the data and check the spec against it: every problem is listed
       before anything is built
    3. Prepare the data: types, calculated columns, rows that cannot be used
       (each one reported with a reason)
    4. Pre-aggregate in Python to the smallest table the filters need
       (one row per period and filter value), so the file stays small
    5. Write the HTML (Plotly.js, CSS, data and a small script, all inline),
       a build log, and optionally a static PNG preview and a browser screenshot

Usage:
    python build_dashboard.py                                   # build the bundled sales dashboard
    python build_dashboard.py --spec specs/east_region_dashboard.yaml
    python build_dashboard.py --spec specs/*.yaml               # one HTML file per spec
    python build_dashboard.py --data my_file.xlsx               # auto mode: no spec needed
    python build_dashboard.py --data my_file.csv --write-spec my_spec.yaml
    python build_dashboard.py --check --spec my_spec.yaml       # validate only

Author : Swaminathan Narayanan
Repo   : https://github.com/Swami529796/excel-to-html-dashboard
"""
from __future__ import annotations

import argparse
import ast
import difflib
import glob
import json
import math
import operator
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402
import yaml  # noqa: E402
from jinja2 import Environment, FileSystemLoader  # noqa: E402
from markupsafe import Markup  # noqa: E402

HERE = Path(__file__).parent
DEFAULT_SPEC = HERE / "specs" / "sales_dashboard.yaml"
TEMPLATES = HERE / "templates"
DEFAULT_MAX_MB = 6.0

AGGS = ("sum", "mean", "count", "min", "max", "ratio")
ADDITIVE = ("sum", "count")                  # the only aggregations that can be stacked or shown as shares
FORMATS = ("inr", "inr_lakh", "inr_crore", "inr_auto", "number", "decimal", "percent")
CHART_TYPES = ("line", "bar", "stacked_bar", "pie", "donut", "scatter", "table")
COMPARES = ("previous_period", "previous_year")
SORTS = ("value_desc", "value_asc", "label")
GRAINS = {"day": "D", "week": "W-SUN", "month": "M", "quarter": "Q"}
KINDS = ("date", "number", "text")
PALETTE = ["#1F4E78", "#E08A00", "#9DB7D5", "#595959", "#5B8C5A", "#B4547A", "#7A6FB0", "#C9A227"]
NAVY, LIGHT, AMBER, GREY = PALETTE[0], PALETTE[2], PALETTE[1], PALETTE[3]

TOP_KEYS = {"title", "subtitle", "data", "calculated", "filters", "kpis", "charts", "output"}
DATA_KEYS = {"file", "sheet", "date_column", "date_grain", "columns", "keep_only"}
FILTER_KEYS = {"date_range", "default_periods", "dropdowns"}
OUTPUT_KEYS = {"file", "max_size_mb"}
METRIC_KEYS = {"value", "agg", "per", "format", "label"}
KPI_KEYS = METRIC_KEYS | {"compare", "target", "higher_is_better"}
CHART_KEYS = METRIC_KEYS | {"type", "title", "group_by", "color", "top_n", "sort", "orientation",
                            "also", "x", "y", "size", "columns"}
PERIOD = "_p"                                # cube column holding the period number


class SpecError(Exception):
    """The spec does not fit the data. Carries every problem found, not just the first."""

    def __init__(self, problems: list[str]):
        self.problems = problems
        super().__init__("\n".join(f"  - {p}" for p in problems))


@dataclass
class Build:
    """Everything one build produced, for the CLI, the preview and the tests."""
    spec: dict
    cube: pd.DataFrame
    periods: list[str]
    year_ago: list[int]
    dim_values: dict[str, list[str]]
    html_path: Path | None = None
    html_bytes: int = 0
    log: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


# ------------------------------------------------------------------ number formats
def indian(value: float, decimals: int = 0) -> str:
    """12345678.9 -> '1,23,45,679' (Indian digit grouping: the last 3 digits, then pairs)."""
    text = f"{abs(value):.{decimals}f}"
    whole, _, fraction = text.partition(".")
    if len(whole) > 3:
        head, tail = whole[:-3], whole[-3:]
        head = ",".join(re.findall(r"\d{1,2}", head[::-1]))[::-1]
        whole = f"{head},{tail}"
    sign = "-" if value < 0 and float(text) != 0 else ""
    return sign + whole + (f".{fraction}" if fraction else "")


def fmt(value, kind: str = "number") -> str:
    """Format one figure the way the dashboard shows it. The JavaScript fmt() mirrors this."""
    if value is None or (isinstance(value, float) and not math.isfinite(value)):
        return "n/a"
    if kind == "inr_auto":
        kind = "inr_crore" if abs(value) >= 1e7 else "inr_lakh" if abs(value) >= 1e5 else "inr"
    sign = "-" if value < 0 else ""
    if kind == "inr":
        return f"{sign}Rs {indian(abs(value))}"
    if kind == "inr_lakh":
        return f"{sign}Rs {indian(abs(value) / 1e5, 2)} L"
    if kind == "inr_crore":
        return f"{sign}Rs {indian(abs(value) / 1e7, 2)} Cr"
    if kind == "percent":
        return f"{value * 100:.1f}%"
    if kind == "decimal":
        return indian(value, 2)
    return indian(value)


def axis_scale(kind: str, largest: float) -> tuple[float, str]:
    """Chart axes show lakh, crore or percent as plain numbers with the unit in the title."""
    if kind == "inr_auto":
        kind = "inr_crore" if largest >= 1e7 else "inr_lakh" if largest >= 1e5 else "inr"
    return {"inr": (1, "Rs"), "inr_lakh": (1e5, "Rs lakh"), "inr_crore": (1e7, "Rs crore"),
            "percent": (0.01, "%")}.get(kind, (1, ""))


# ------------------------------------------------------------------ reading
def read_table(path: Path, sheet: str | int | None = None) -> pd.DataFrame:
    if not path.exists():
        raise SpecError([f"data file not found: {path}"])
    suffix = path.suffix.lower()
    if suffix in (".csv", ".txt"):
        return pd.read_csv(path)
    if suffix in (".xlsx", ".xlsm", ".xls"):
        try:
            return pd.read_excel(path, sheet_name=sheet if sheet is not None else 0)
        except ValueError as error:                # unknown sheet name
            sheets = pd.ExcelFile(path).sheet_names
            raise SpecError([f"sheet '{sheet}' not found in {path.name}; the sheets are {sheets}"]) from error
    raise SpecError([f"unsupported file type '{suffix}': use .xlsx, .xls, .xlsm or .csv"])


def load_spec(path: Path) -> dict:
    """Read a YAML spec. Relative paths inside it are relative to the spec file."""
    try:
        spec = yaml.safe_load(path.read_text(encoding="utf-8"))
    except yaml.YAMLError as error:
        raise SpecError([f"{path.name} is not valid YAML: {error}"]) from error
    if not isinstance(spec, dict):
        raise SpecError([f"{path.name} must contain a YAML mapping (key: value lines)"])
    spec["_base"] = str(path.parent.resolve())
    spec["_name"] = path.stem
    return spec


def resolve(spec: dict, relative: str) -> Path:
    path = Path(relative)
    return path if path.is_absolute() else Path(spec.get("_base", ".")) / path


def infer_kinds(df: pd.DataFrame, date_column: str | None, forced: dict) -> dict[str, str]:
    """Each column becomes date, number or text. A text column that is at least 90% numbers is a
    number column with a few bad cells (which are reported later, not hidden)."""
    kinds = {}
    for name in df.columns:
        series = df[name]
        if name in forced:
            kinds[name] = forced[name]
        elif name == date_column or pd.api.types.is_datetime64_any_dtype(series):
            kinds[name] = "date"
        elif pd.api.types.is_bool_dtype(series):
            kinds[name] = "text"
        elif pd.api.types.is_numeric_dtype(series):
            kinds[name] = "number"
        else:
            present = series.dropna()
            numeric = pd.to_numeric(present, errors="coerce").notna().mean() if len(present) else 0
            kinds[name] = "number" if numeric >= 0.9 else "text"
    return kinds


# ------------------------------------------------------------------ calculated columns
BINARY = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul, ast.Div: operator.truediv}


def parse_expression(text: str) -> tuple[ast.Expression, dict[str, str], set[str]]:
    """Parse column arithmetic. Allowed: column names, numbers, + - * / and brackets.
    Names with spaces go in backticks: `Target Revenue`. Nothing else is accepted, so a
    spec can never run code: there are no function calls, attributes or imports."""
    quoted: dict[str, str] = {}

    def hold(match: re.Match) -> str:
        key = f"__col{len(quoted)}"
        quoted[key] = match.group(1)
        return key

    source = re.sub(r"`([^`]+)`", hold, str(text))
    try:
        tree = ast.parse(source.strip(), mode="eval")
    except SyntaxError as error:
        raise ValueError(f"'{text}' is not a valid expression") from error
    for node in ast.walk(tree):
        if isinstance(node, (ast.Expression, ast.BinOp, ast.UnaryOp, ast.USub, ast.UAdd, ast.Load, ast.Name)):
            continue
        if isinstance(node, tuple(BINARY)):
            continue
        if isinstance(node, ast.Constant) and type(node.value) in (int, float):
            continue
        what = {ast.Call: "a function call", ast.Attribute: "an attribute", ast.Compare: "a comparison",
                ast.Pow: "the ** operator", ast.Constant: "a text value"}.get(type(node), type(node).__name__)
        raise ValueError(f"'{text}' uses {what}; only column names, numbers, + - * / and brackets are allowed")
    names = {quoted.get(n.id, n.id) for n in ast.walk(tree) if isinstance(n, ast.Name)}
    return tree, quoted, names


def evaluate(tree: ast.Expression, quoted: dict, df: pd.DataFrame) -> pd.Series:
    def walk(node):
        if isinstance(node, ast.Expression):
            return walk(node.body)
        if isinstance(node, ast.Constant):
            return node.value
        if isinstance(node, ast.Name):
            return df[quoted.get(node.id, node.id)]
        if isinstance(node, ast.UnaryOp):
            return -walk(node.operand) if isinstance(node.op, ast.USub) else walk(node.operand)
        return BINARY[type(node.op)](walk(node.left), walk(node.right))
    result = walk(tree)
    if not isinstance(result, pd.Series):
        result = pd.Series(float(result), index=df.index)
    return result.astype(float).replace([np.inf, -np.inf], np.nan)


def expression_columns(expression: str) -> set[str]:
    return parse_expression(expression)[2]


# ------------------------------------------------------------------ validation
def suggest(name, options) -> str:
    close = difflib.get_close_matches(str(name), [str(o) for o in options], n=1, cutoff=0.6)
    return f" (did you mean '{close[0]}'?)" if close else ""


def unknown_keys(where: str, block: dict, allowed: set) -> list[str]:
    return [f"{where}: unknown setting '{key}'{suggest(key, allowed)}" for key in block if key not in allowed]


def metrics_of(item: dict) -> list[dict]:
    """Every value a KPI or chart computes, as metric dicts (value, agg, per, format)."""
    if item.get("type") == "scatter":
        return [item[k] for k in ("x", "y", "size") if isinstance(item.get(k), dict)]
    if item.get("type") == "table":
        return [c for c in item.get("columns") or [] if isinstance(c, dict)]
    found = [item]
    for extra in item.get("also") or []:
        found.append({"value": extra, "agg": item.get("agg", "sum"), "format": item.get("format")})
    return found


def validate(spec: dict, kinds: dict[str, str]) -> list[str]:
    """Check the spec against the columns of the data. Returns every problem found."""
    problems = unknown_keys("spec", {k: v for k, v in spec.items() if not k.startswith("_")}, TOP_KEYS)
    data = spec.get("data") or {}
    problems += unknown_keys("data", data, DATA_KEYS)
    columns = list(kinds)
    sheet = data.get("sheet", "the data")

    def exists(where: str, name, allowed_kinds=None, pool=None) -> bool:
        pool = pool if pool is not None else known
        if name not in pool:
            problems.append(f"{where}: '{name}' is not a column in {sheet} or a calculated column"
                            f"{suggest(name, pool)}")
            return False
        if allowed_kinds and pool[name] not in allowed_kinds:
            problems.append(f"{where}: '{name}' is a {pool[name]} column; a {' or '.join(allowed_kinds)} "
                            f"column is needed here")
            return False
        return True

    known = dict(kinds)
    for name, kind in (data.get("columns") or {}).items():
        if name not in kinds:
            problems.append(f"data.columns: '{name}' is not a column in {sheet}{suggest(name, columns)}")
        elif kind not in KINDS:
            problems.append(f"data.columns: type '{kind}' for '{name}' must be one of {', '.join(KINDS)}")
    date_column = data.get("date_column")
    if date_column is not None and exists("data.date_column", date_column, ("date",)):
        pass
    if data.get("date_grain", "month") not in GRAINS:
        problems.append(f"data.date_grain: '{data.get('date_grain')}' must be one of {', '.join(GRAINS)}")
    for name, values in (data.get("keep_only") or {}).items():
        if exists("data.keep_only", name, ("text",)) and not isinstance(values, list):
            problems.append(f"data.keep_only: the values for '{name}' must be a list, e.g. [East]")

    for name, expression in (spec.get("calculated") or {}).items():
        where = f"calculated '{name}'"
        if name in kinds:
            problems.append(f"{where}: a column with this name already exists in {sheet}")
            continue
        try:
            used = expression_columns(expression)
        except ValueError as error:
            problems.append(f"{where}: {error}")
            continue
        if all([exists(where, col, ("number",)) for col in sorted(used)]):
            known[name] = "number"

    filters = spec.get("filters") or {}
    problems += unknown_keys("filters", filters, FILTER_KEYS)
    if filters.get("date_range") and not date_column:
        problems.append("filters.date_range: needs data.date_column")
    dp = filters.get("default_periods")
    if dp is not None and (not isinstance(dp, int) or dp < 1):
        problems.append("filters.default_periods: must be a whole number of periods, 1 or more")
    for item in filters.get("dropdowns") or []:
        name = item.get("column") if isinstance(item, dict) else item
        exists("filters.dropdowns", name, ("text",))

    dims = {k: v for k, v in known.items() if v == "text"}
    if date_column:
        dims[date_column] = "date"

    def check_metric(where: str, m: dict, additive_only=False):
        problems.extend(unknown_keys(where, m, KPI_KEYS if where.startswith("kpis") else CHART_KEYS))
        agg = m.get("agg", "sum")
        if agg not in AGGS:
            problems.append(f"{where}: aggregation '{agg}' must be one of {', '.join(AGGS)}{suggest(agg, AGGS)}")
        elif additive_only and agg not in ADDITIVE:
            problems.append(f"{where}: a stacked bar, pie or donut adds parts to a whole, so its "
                            f"aggregation must be sum or count, not '{agg}'")
        if m.get("value") is None and agg != "count":
            problems.append(f"{where}: 'value' (the column to aggregate) is missing")
        elif m.get("value") is not None:
            exists(where, m["value"], ("number",))
        if agg == "ratio":
            if m.get("per") is None:
                problems.append(f"{where}: agg 'ratio' needs 'per' (the column to divide by)")
            else:
                exists(where, m["per"], ("number",))
        if m.get("format", "number") not in FORMATS:
            problems.append(f"{where}: format '{m.get('format')}' must be one of {', '.join(FORMATS)}"
                            f"{suggest(m.get('format'), FORMATS)}")

    for i, kpi in enumerate(spec.get("kpis") or []):
        where = f"kpis[{i + 1}] '{kpi.get('label', '?')}'"
        check_metric(where, kpi)
        if kpi.get("compare") is not None:
            if kpi["compare"] not in COMPARES:
                problems.append(f"{where}: compare '{kpi['compare']}' must be one of {', '.join(COMPARES)}")
            elif not date_column:
                problems.append(f"{where}: compare needs data.date_column")
        target = kpi.get("target")
        if target is not None and not isinstance(target, (int, float)):
            exists(where, target, ("number",))

    for i, chart in enumerate(spec.get("charts") or []):
        kind = chart.get("type")
        where = f"charts[{i + 1}] '{chart.get('title', kind)}'"
        if kind not in CHART_TYPES:
            problems.append(f"{where}: type '{kind}' must be one of {', '.join(CHART_TYPES)}"
                            f"{suggest(kind, CHART_TYPES)}")
            continue
        problems.extend(unknown_keys(where, chart, CHART_KEYS))
        if kind == "line" and not date_column:
            problems.append(f"{where}: a line chart shows a trend, so it needs data.date_column")
        by = chart.get("group_by")
        by_list = by if isinstance(by, list) else [by] if by is not None else []
        if kind in ("bar", "stacked_bar", "pie", "donut", "scatter", "table") and not by_list:
            problems.append(f"{where}: 'group_by' is missing")
        for name in by_list:
            exists(where, name, None, dims)
        if chart.get("color") is not None:
            if kind not in ("line", "stacked_bar"):
                problems.append(f"{where}: 'color' only applies to line and stacked_bar charts")
            exists(where, chart["color"], ("text",))
        elif kind == "stacked_bar":
            problems.append(f"{where}: a stacked bar needs 'color' (the column that makes the stacks)")
        if chart.get("sort", "value_desc") not in SORTS:
            problems.append(f"{where}: sort '{chart.get('sort')}' must be one of {', '.join(SORTS)}")
        top = chart.get("top_n")
        if top is not None and (not isinstance(top, int) or top < 1):
            problems.append(f"{where}: top_n must be a whole number, 1 or more")
        if chart.get("orientation", "v") not in ("h", "v"):
            problems.append(f"{where}: orientation must be h or v")
        if kind == "scatter":
            for axis in ("x", "y"):
                if not isinstance(chart.get(axis), dict):
                    problems.append(f"{where}: '{axis}' must describe a value, e.g. {{value: Revenue, agg: sum}}")
        if kind == "table" and not chart.get("columns"):
            problems.append(f"{where}: a table needs 'columns' (a list of values to show)")
        for m in metrics_of(chart):
            check_metric(where, m, additive_only=kind in ("stacked_bar", "pie", "donut"))
    if not spec.get("kpis") and not spec.get("charts"):
        problems.append("spec: there are no kpis and no charts to show")
    return problems


# ------------------------------------------------------------------ preparing the data
def prepare(df: pd.DataFrame, spec: dict, kinds: dict, log: list[str]) -> pd.DataFrame:
    """Apply types, keep_only and calculated columns, and give every row its period.
    Nothing is dropped without a line in the log saying how many rows and why."""
    data = spec["data"]
    df = df.copy()
    for name, values in (data.get("keep_only") or {}).items():
        before = len(df)
        wanted = [str(v) for v in values]
        present = set(df[name].astype(str))
        missing = [v for v in wanted if v not in present]
        if missing:
            raise SpecError([f"data.keep_only: {name} has no rows for {missing}; "
                             f"the values are {sorted(present)[:10]}"])
        df = df[df[name].astype(str).isin(wanted)]
        log.append(f"keep_only: kept {len(df):,} of {before:,} rows where {name} is {', '.join(wanted)}")
    for name, kind in kinds.items():
        if kind == "number" and not pd.api.types.is_numeric_dtype(df[name]):
            raw = df[name]
            df[name] = pd.to_numeric(raw, errors="coerce")
            bad = raw.notna() & df[name].isna() & (raw.astype(str).str.strip() != "")
            if bad.any():
                examples = ", ".join(sorted({repr(str(v)) for v in raw[bad]})[:3])
                log.append(f"{name}: {bad.sum()} value(s) are not numbers ({examples}) and are treated as blank")
        elif kind == "text":
            blank = df[name].isna()
            df[name] = df[name].astype(str).where(~blank, "(blank)")
            if blank.any():
                log.append(f"{name}: {blank.sum()} blank cell(s) are shown as '(blank)'")

    for name, expression in (spec.get("calculated") or {}).items():
        tree, quoted, _ = parse_expression(expression)
        df[name] = evaluate(tree, quoted, df)
        log.append(f"Calculated column '{name}' = {expression}")

    date_column = data.get("date_column")
    if date_column:
        dates = pd.to_datetime(df[date_column], errors="coerce", format="mixed")
        bad = dates.isna()
        if bad.any():
            log.append(f"{date_column}: {bad.sum()} row(s) have a blank or unreadable date and are left out "
                       f"(source rows {', '.join(str(i + 2) for i in df.index[bad][:5])})")
        df = df[~bad].assign(**{date_column: dates[~bad]})
    return df


def periods_of(dates: pd.Series, grain: str) -> tuple[pd.PeriodIndex, pd.Series]:
    """A continuous run of periods from the first to the last date (gaps stay, as empty periods)."""
    freq = GRAINS[grain]
    stamped = dates.dt.to_period(freq)
    return pd.period_range(stamped.min(), stamped.max(), freq=freq), stamped


def period_label(period: pd.Period, grain: str) -> str:
    start = period.start_time
    if grain == "month":
        return start.strftime("%b %Y")
    if grain == "quarter":
        return f"{start.strftime('%b')}-{period.end_time.strftime('%b %Y')}"
    if grain == "week":
        return "Wk " + start.strftime("%d %b %Y")
    return start.strftime("%d %b %Y")


def dims_needed(spec: dict) -> list[str]:
    """Text columns the browser must be able to filter or group by. Nothing else is embedded."""
    date_column = spec["data"].get("date_column")
    names = []
    for item in (spec.get("filters") or {}).get("dropdowns") or []:
        names.append(item.get("column") if isinstance(item, dict) else item)
    for chart in spec.get("charts") or []:
        by = chart.get("group_by")
        names += by if isinstance(by, list) else [by]
        names.append(chart.get("color"))
    return list(dict.fromkeys(n for n in names if n and n != date_column))


def measures_needed(spec: dict) -> tuple[list[str], set[str]]:
    """Numeric columns the browser needs, and whether min or max must be kept as well."""
    columns, extremes = [], set()
    items = list(spec.get("kpis") or []) + [m for c in spec.get("charts") or [] for m in metrics_of(c)]
    for m in items:
        for key in ("value", "per"):
            if m.get(key) is not None:
                columns.append(m[key])
        if m.get("agg") in ("min", "max"):
            extremes.add(f"{m['value']}|{m['agg']}")
        if m.get("target") is not None and not isinstance(m["target"], (int, float)):
            columns.append(m["target"])
    return list(dict.fromkeys(columns)), extremes


def build_cube(df: pd.DataFrame, spec: dict):
    """Aggregate the rows to one row per period and combination of filter/group values.

    For each numeric column the cube keeps the sum and the count of non-blank cells,
    which is enough to rebuild a sum, an average (sum / count) or a ratio of two sums
    for ANY selection in the browser. min and max are kept only when a spec asks for them.
    """
    data = spec["data"]
    date_column, grain = data.get("date_column"), data.get("date_grain", "month")
    if date_column and len(df):
        periods, stamped = periods_of(df[date_column], grain)
        df = df.assign(**{PERIOD: stamped.map({p: i for i, p in enumerate(periods)}).astype(int)})
        labels = [period_label(p, grain) for p in periods]
        index = {p: i for i, p in enumerate(periods)}
        year_ago = [index.get((p.start_time - pd.DateOffset(years=1)).to_period(GRAINS[grain]), -1)
                    for p in periods]
    else:
        df = df.assign(**{PERIOD: 0})
        labels, year_ago = ["All"], [-1]
    dims = dims_needed(spec)
    measures, extremes = measures_needed(spec)
    agg = {"_n": (PERIOD, "size")}
    for col in measures:
        agg[f"{col}|sum"] = (col, "sum")
        agg[f"{col}|cnt"] = (col, "count")
    for key in extremes:
        col, how = key.split("|")
        agg[key] = (col, how)
    cube = df.groupby([PERIOD] + dims, observed=True, sort=True).agg(**agg).reset_index()
    for key in agg:
        if key.endswith("|sum") or key.endswith("|min") or key.endswith("|max"):
            cube[key] = cube[key].round(2)
    dim_values = {d: sorted(cube[d].unique().tolist()) for d in dims}
    return cube, labels, year_ago, dim_values


# ------------------------------------------------------------------ aggregation (mirrored in dashboard.js)
def collapse(cube: pd.DataFrame, by: list[str] | None = None) -> pd.DataFrame:
    """Add up cube rows (per group, or all of them into one row)."""
    how = {c: ("min" if c.endswith("|min") else "max" if c.endswith("|max") else "sum")
           for c in cube.columns if "|" in c or c == "_n"}
    if not by:
        return pd.DataFrame([{c: getattr(cube[c], h)() for c, h in how.items()}])
    return cube.groupby(by, sort=False).agg(how)


def metric(frame: pd.DataFrame, m: dict) -> pd.Series:
    """Evaluate a metric on collapsed cube rows: the same rule as metricOf() in the browser."""
    agg, value = m.get("agg", "sum"), m.get("value")
    if agg == "count":
        return (frame[f"{value}|cnt"] if value else frame["_n"]).astype(float)
    total, count = frame[f"{value}|sum"], frame[f"{value}|cnt"]
    if agg == "sum":
        result = total.where(count > 0)
    elif agg == "mean":
        result = total / count.where(count > 0)
    elif agg in ("min", "max"):
        result = frame[f"{value}|{agg}"].where(count > 0)
    else:
        per = frame[f"{m['per']}|sum"]
        result = (total / per.where(per != 0)).where(count > 0)
    return result.astype(float)


def one(frame: pd.DataFrame, m: dict) -> float:
    if frame.empty:
        return float("nan")
    return float(metric(collapse(frame), m).iloc[0])


def select(cube: pd.DataFrame, periods, filters: dict | None = None) -> pd.DataFrame:
    rows = cube[cube[PERIOD].isin(list(periods))]
    for name, value in (filters or {}).items():
        if value not in (None, "All"):
            rows = rows[rows[name] == value]
    return rows


def default_state(build: Build) -> dict:
    n = len(build.periods)
    keep = (build.spec.get("filters") or {}).get("default_periods") or n
    filters = {}
    for item in (build.spec.get("filters") or {}).get("dropdowns") or []:
        if isinstance(item, dict) and item.get("default") is not None:
            filters[item["column"]] = str(item["default"])
    return {"start": max(0, n - keep), "end": n - 1, "filters": filters}


def kpi_results(build: Build, state: dict) -> list[dict]:
    """Every KPI card for one filter state: value, comparison and change."""
    start, end, filters = state["start"], state["end"], state["filters"]
    current = select(build.cube, range(start, end + 1), filters)
    results = []
    for kpi in build.spec.get("kpis") or []:
        value = one(current, kpi)
        base, note = float("nan"), ""
        if kpi.get("compare") == "previous_period":
            length = end - start + 1
            if start - length >= 0:
                base = one(select(build.cube, range(start - length, start), filters), kpi)
            note = "vs previous period"
        elif kpi.get("compare") == "previous_year":
            earlier = [build.year_ago[i] for i in range(start, end + 1)]
            if min(earlier) >= 0:
                base = one(select(build.cube, earlier, filters), kpi)
            note = "vs last year"
        elif kpi.get("target") is not None:
            target = kpi["target"]
            base = (float(target) if isinstance(target, (int, float))
                    else one(current, {"value": target, "agg": "sum"}))
        results.append({"label": kpi.get("label", kpi.get("value")), "value": value, "base": base,
                        "agg": kpi.get("agg", "sum"),
                        "text": fmt(value, kpi.get("format", "number")), "note": note,
                        "change": change_text(kpi, value, base)})
    return results


def change_text(kpi: dict, value: float, base: float) -> str:
    if not (math.isfinite(value) and math.isfinite(base)) or base == 0:
        return "n/a"
    if kpi.get("target") is not None:
        return f"{value / base * 100:.1f}% of target ({fmt(base, kpi.get('format', 'number'))})"
    if kpi.get("format") == "percent":
        return f"{(value - base) * 100:+.1f} pts"
    return f"{(value / base - 1) * 100:+.1f}%"


def grouped(rows: pd.DataFrame, by: list[str], m: dict, date_column: str | None,
            sort: str = "value_desc", top_n: int | None = None) -> pd.Series:
    """Metric per group, sorted and cut to the top N. Grouping by the date column means by period."""
    keys = [PERIOD if b == date_column else b for b in by]
    if rows.empty:
        return pd.Series(dtype=float)
    values = metric(collapse(rows, keys), m)
    if keys == [PERIOD]:
        values = values.sort_index()                     # time always runs left to right
    elif sort == "label":
        values = values.sort_index()
    else:
        values = values.sort_values(ascending=sort == "value_asc", na_position="last", kind="stable")
    return values.head(top_n) if top_n else values


def chart_data(build: Build, chart: dict, state: dict) -> dict:
    """The numbers behind one chart for one filter state (used by the PNG preview and the tests)."""
    date_column = build.spec["data"].get("date_column")
    span = range(state["start"], state["end"] + 1)
    rows = select(build.cube, span, state["filters"])
    kind = chart["type"]
    by = chart.get("group_by")
    by = by if isinstance(by, list) else [by]
    if kind == "line":
        x = [build.periods[i] for i in span]
        series = []
        if chart.get("color"):
            totals = grouped(rows, [chart["color"]], chart, None, top_n=8)   # the 8 largest series
            for name in totals.index:
                values = grouped(rows[rows[chart["color"]] == name], [date_column], chart, date_column)
                series.append({"name": name, "values": [values.get(i, np.nan) for i in span]})
        else:
            for m in metrics_of(chart):
                values = grouped(rows, [date_column], m, date_column)
                series.append({"name": m["value"], "values": [values.get(i, np.nan) for i in span]})
        return {"x": x, "series": series}
    if kind in ("bar", "pie", "donut"):
        top = chart.get("top_n") or (6 if kind != "bar" else None)
        values = grouped(rows, by, chart, date_column, chart.get("sort", "value_desc"))
        labels = [label_of(build, by, k) for k in values.index]
        if top and len(values) > top:
            if kind == "bar":
                values, labels = values.head(top), labels[:top]
            else:
                rest = values.iloc[top - 1:].sum()
                values = pd.concat([values.head(top - 1), pd.Series([rest], index=["Other"])])
                labels = labels[:top - 1] + ["Other"]
        return {"labels": labels, "values": values.tolist()}
    if kind == "stacked_bar":
        x_values = grouped(rows, by, chart, date_column, chart.get("sort", "value_desc"), chart.get("top_n"))
        stacks = grouped(rows, [chart["color"]], chart, None)
        series = []
        for name in stacks.index:
            part = grouped(rows[rows[chart["color"]] == name], by, chart, date_column)
            series.append({"name": name, "values": [part.get(k, 0.0) for k in x_values.index]})
        return {"labels": [label_of(build, by, k) for k in x_values.index], "series": series}
    if kind == "scatter":
        x = grouped(rows, by, chart["x"], date_column, "label")
        y = grouped(rows, by, chart["y"], date_column, "label")
        return {"labels": [label_of(build, by, k) for k in x.index], "x": x.tolist(), "y": y.reindex(x.index).tolist()}
    columns = chart["columns"]
    first = grouped(rows, by, columns[0], date_column, chart.get("sort", "value_desc"), chart.get("top_n"))
    table = [label_of(build, by, k).split(" | ") + [fmt(grouped(rows, by, c, date_column).get(k, np.nan),
                                             c.get("format", "number")) for c in columns] for k in first.index]
    return {"header": [str(b) for b in by] + [c.get("label", c["value"]) for c in columns], "rows": table,
            "label_columns": len(by)}


def label_of(build: Build, by: list[str], key) -> str:
    keys = key if isinstance(key, tuple) else (key,)
    date_column = build.spec["data"].get("date_column")
    parts = [build.periods[k] if b == date_column else str(k) for b, k in zip(by, keys)]
    return " | ".join(parts)


# ------------------------------------------------------------------ auto mode
MEAN_WORDS = re.compile(r"rate|price|pct|percent|%|avg|average|ratio|score|age|margin|days|duration", re.I)
MONEY_WORDS = re.compile(r"revenue|sales|amount|amt|cost|profit|value|price|bill|spend|inr|rs\b|income|"
                         r"expense|salary|budget|target", re.I)
ID_WORDS = re.compile(r"(^|[\s_])(id|code|no|num|number|zip|pin|pincode|year|phone|mobile)$", re.I)


def auto_spec(df: pd.DataFrame, data_file: Path, sheet=None) -> dict:
    """Build a sensible default spec from what the file contains. The rules are in the README."""
    date_column = None
    for name in df.columns:
        series = df[name]
        if pd.api.types.is_datetime64_any_dtype(series):
            date_column = name
            break
        if series.dtype == object and ID_WORDS.search(str(name)) is None:
            present = series.dropna().astype(str)
            if len(present) and not pd.to_numeric(present, errors="coerce").notna().any():
                parsed = pd.to_datetime(present, errors="coerce", format="mixed")
                if parsed.notna().mean() >= 0.9:
                    date_column = name
                    break
    kinds = infer_kinds(df, date_column, {})
    rows = len(df)
    measures, low, high = [], [], []
    for name, kind in kinds.items():
        series = df[name]
        if kind == "number":
            values = pd.to_numeric(series, errors="coerce")
            steps = values.dropna().sort_values().diff().dropna()
            is_id = ID_WORDS.search(str(name)) or (len(steps) > 20 and steps.eq(1).all())   # 1001, 1002, ...
            if not is_id and values.notna().any():
                measures.append(name)
        elif kind == "text":
            distinct = series.nunique(dropna=True)
            if 2 <= distinct <= 25 and distinct <= max(2, rows * 0.5):
                low.append(name)
            elif distinct > 25:
                high.append(name)

    def measure(name):
        agg = "mean" if MEAN_WORDS.search(str(name)) else "sum"
        money = MONEY_WORDS.search(str(name)) is not None
        return {"value": name, "agg": agg, "format": "inr_auto" if money else ("decimal" if agg == "mean" else "number")}

    measures.sort(key=lambda n: MONEY_WORDS.search(str(n)) is None)   # money columns lead (stable sort)
    spec: dict = {"title": f"{data_file.stem.replace('_', ' ').title()} Dashboard",
                  "subtitle": "Default dashboard built automatically from the columns of the file.",
                  "data": {"file": str(data_file.resolve())},
                  "output": {"file": str((Path.cwd() / "output" / f"{data_file.stem}.html").resolve())},
                  "_base": str(Path.cwd()), "_name": data_file.stem}
    if sheet is not None:
        spec["data"]["sheet"] = sheet
    if date_column:
        dates = pd.to_datetime(df[date_column], errors="coerce", format="mixed").dropna()
        span = (dates.max() - dates.min()).days
        grain = "day" if span <= 92 else "month" if span <= 6 * 366 else "quarter"
        spec["data"]["date_column"] = date_column
        spec["data"]["date_grain"] = grain
    spec["filters"] = {"date_range": bool(date_column), "dropdowns": low[:4]}
    if date_column:
        count = len(periods_of(dates, grain)[0])
        if count >= 2:              # open on the latest half, so every KPI has an earlier period to compare with
            spec["filters"]["default_periods"] = count // 2
    compare = {"compare": "previous_period"} if date_column else {}
    spec["kpis"] = [{"label": "Rows", "agg": "count", "format": "number", **compare}]
    spec["kpis"] += [{"label": str(n).replace("_", " ").title(), **measure(n), **compare} for n in measures[:4]]
    charts = []
    if measures:
        lead = measure(measures[0])
        title = str(measures[0]).replace("_", " ")
        if date_column:
            charts.append({"type": "line", "title": f"{title} over time", **lead})
            if low and lead["agg"] == "sum":
                charts.append({"type": "stacked_bar", "title": f"{title} by {low[0]} over time",
                               "group_by": date_column, "color": low[0], **lead})
        for name in low[:3]:
            shares = df[name].nunique() <= 6 and lead["agg"] == "sum"     # few parts of a whole
            kind = "donut" if shares and not any(c["type"] == "donut" for c in charts) else "bar"
            charts.append({"type": kind, "title": f"{title} by {name}", "group_by": name, **lead,
                           **({"top_n": 10, "orientation": "h"} if kind == "bar" else {})})
        detail = high[0] if high else max(low, key=lambda n: df[n].nunique()) if low else None
        if detail:
            charts.append({"type": "table", "title": f"Top 10 {detail} by {title}", "group_by": [detail],
                           "top_n": 10, "columns": [{"label": str(n).replace("_", " "), **measure(n)}
                                                    for n in measures[:4]]})
    else:
        for name in low[:3]:
            charts.append({"type": "bar", "title": f"Rows by {name}", "group_by": name, "agg": "count",
                           "format": "number"})
    spec["charts"] = charts
    return spec


def spec_as_yaml(spec: dict, folder: Path | None = None) -> str:
    """The spec as YAML. With a folder, file paths are written relative to it (where the YAML is saved)."""
    clean = json.loads(json.dumps({k: v for k, v in spec.items() if not k.startswith("_")}))
    if folder is not None:
        for block in ("data", "output"):
            if (clean.get(block) or {}).get("file"):
                path = resolve(spec, clean[block]["file"]).resolve()
                try:
                    clean[block]["file"] = Path(os.path.relpath(path, folder.resolve())).as_posix()
                except ValueError:                 # different drive letters: keep the full path
                    clean[block]["file"] = path.as_posix()
    return yaml.safe_dump(clean, sort_keys=False, allow_unicode=True, width=110)


# ------------------------------------------------------------------ html
def payload(build: Build, source_name: str) -> dict:
    """The JSON embedded in the page: the cube in columns, with text values stored as numbers."""
    cube = build.cube
    spec = {k: v for k, v in build.spec.items() if not k.startswith("_") and k != "data"}
    columns = {"p": cube[PERIOD].tolist(), "n": cube["_n"].astype(int).tolist(), "dims": {}, "m": {}}
    for dim, values in build.dim_values.items():
        codes = {v: i for i, v in enumerate(values)}
        columns["dims"][dim] = cube[dim].map(codes).astype(int).tolist()
    for col in cube.columns:
        if "|" in col:
            series = cube[col]
            columns["m"][col] = [None if pd.isna(v) else (int(v) if float(v).is_integer() else float(v))
                                 for v in series]
    state = default_state(build)
    return {"spec": spec, "dateColumn": build.spec["data"].get("date_column"), "periods": build.periods,
            "yearAgo": build.year_ago, "dimValues": build.dim_values, "cube": columns, "state": state,
            "palette": PALETTE, "source": source_name}


def render_html(build: Build, source_name: str) -> tuple[str, dict]:
    from plotly.offline import get_plotlyjs
    env = Environment(loader=FileSystemLoader(TEMPLATES), autoescape=True)
    data_json = json.dumps(payload(build, source_name), separators=(",", ":"), allow_nan=False)
    data_json = data_json.replace("<", "\\u003c")          # nothing in the data can close the script tag
    plotly_js = get_plotlyjs()
    script = (TEMPLATES / "dashboard.js").read_text(encoding="utf-8")
    css = (TEMPLATES / "dashboard.css").read_text(encoding="utf-8")
    spec = build.spec
    filters = spec.get("filters") or {}
    dropdowns = [d.get("column") if isinstance(d, dict) else d for d in filters.get("dropdowns") or []]
    html = env.get_template("dashboard.html.j2").render(
        title=spec.get("title", "Dashboard"), subtitle=spec.get("subtitle", ""),
        source=source_name, built=datetime.now().strftime("%d %b %Y %H:%M"),
        latest=build.periods[-1] if build.periods else "", date_range=bool(filters.get("date_range")),
        dropdowns=dropdowns, kpis=spec.get("kpis") or [], charts=spec.get("charts") or [],
        css=Markup(css), plotly_js=Markup(plotly_js), data_json=Markup(data_json), script=Markup(script))
    sizes = {"plotly": len(plotly_js.encode()), "data": len(data_json.encode())}
    return html, sizes


# ------------------------------------------------------------------ static preview (matplotlib)
def draw_preview(build: Build, path: Path, max_charts: int = 4) -> Path:
    """A PNG of the default view: the KPI cards and the first charts, drawn with matplotlib
    from the same numbers the browser computes. Used for README images and email bodies."""
    state = default_state(build)
    kpis = kpi_results(build, state)
    charts = [c for c in build.spec.get("charts") or [] if c["type"] != "table"][:max_charts]
    tables = [c for c in build.spec.get("charts") or [] if c["type"] == "table"]
    if len(charts) % 2 and tables:
        charts.append(tables[0])                      # fill the empty slot with the first table
    rows = math.ceil(len(charts) / 2)
    fig = plt.figure(figsize=(13, 2.3 + 3.9 * rows), dpi=110)
    grid = fig.add_gridspec(1 + rows, 2, height_ratios=[0.75] + [2.6] * rows, hspace=0.5, wspace=0.36,
                            left=0.1, right=0.97, top=0.9, bottom=0.07)
    span = f"{build.periods[state['start']]} to {build.periods[state['end']]}"
    fig.suptitle(build.spec.get("title", "Dashboard"), x=0.1, ha="left", fontsize=15, color=NAVY,
                 fontweight="bold")
    lead = next((k for k in kpis if k["change"] != "n/a" and k["agg"] != "count"), kpis[0] if kpis else None)
    headline = f"{lead['label']} {lead['text']}, {lead['change']} {lead['note']}".strip() + ". " if lead else ""
    fig.text(0.1, 0.925 + 0.02 / rows, f"{headline}Default view: {span}, all filters set to All.",
             fontsize=10, color=GREY)
    strip = fig.add_subplot(grid[0, :])
    strip.axis("off")
    width = 1 / max(len(kpis), 1)
    for i, k in enumerate(kpis):
        x = i * width
        strip.add_patch(plt.Rectangle((x + 0.005, 0.02), width - 0.01, 0.96, transform=strip.transAxes,
                                      facecolor="#F2F5F9", edgecolor=LIGHT, linewidth=1))
        strip.text(x + 0.02, 0.78, k["label"], transform=strip.transAxes, fontsize=9.5, color=GREY)
        strip.text(x + 0.02, 0.42, k["text"], transform=strip.transAxes, fontsize=15, color=NAVY,
                   fontweight="bold")
        if k["change"] != "n/a" or k["note"]:
            colour = AMBER if k["change"].startswith("-") else GREY
            strip.text(x + 0.02, 0.12, f"{k['change']} {k['note']}".strip(), transform=strip.transAxes,
                       fontsize=8.5, color=colour)
    for i, chart in enumerate(charts):
        ax = fig.add_subplot(grid[1 + i // 2, i % 2])
        draw_chart(ax, build, chart, state)
    path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(path, bbox_inches="tight", pad_inches=0.25)
    plt.close(fig)
    return path


def draw_chart(ax, build: Build, chart: dict, state: dict) -> None:
    data = chart_data(build, chart, state)
    kind, form = chart["type"], chart.get("format", "number")
    has_legend = kind == "stacked_bar" or (kind == "line" and (chart.get("color") or chart.get("also")))
    ax.set_title(chart.get("title", kind), loc="left", fontsize=11, color=NAVY, pad=22 if has_legend else 6)
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    ax.tick_params(labelsize=8.5, colors=GREY)
    if kind == "table":
        ax.axis("off")
        shown = data["rows"][:8]
        table = ax.table(cellText=shown or None, colLabels=data["header"], loc="upper left", cellLoc="right",
                         colLoc="right", bbox=[0, 0, 1, 0.95])
        table.auto_set_font_size(False)
        table.set_fontsize(8.5)
        widths = [max(len(str(row[c])) for row in [data["header"]] + shown) + 2 for c in range(len(data["header"]))]
        for (r, c), cell in table.get_celld().items():
            cell.set_edgecolor("#DDE3EA")
            cell.set_width(widths[c] / sum(widths))
            cell.get_text().set_color(NAVY if r == 0 else "#222B36")
            if c < data["label_columns"]:
                cell.get_text().set_ha("left")
                cell.PAD = 0.03
        return
    if kind in ("pie", "donut"):
        total = sum(v for v in data["values"] if pd.notna(v)) or 1
        labels = [f"{label} {v / total:.0%}" for label, v in zip(data["labels"], data["values"])]
        ax.pie(data["values"], labels=labels, colors=PALETTE, startangle=90, counterclock=False,
               textprops={"fontsize": 9, "color": GREY},
               wedgeprops={"width": 0.42 if kind == "donut" else 1, "edgecolor": "white"})
        ax.axis("equal")
        return
    if kind == "scatter":
        sx, ux = axis_scale(chart["x"].get("format", "number"), max(map(abs, data["x"]), default=0))
        sy, uy = axis_scale(chart["y"].get("format", "number"), max(map(abs, data["y"]), default=0))
        xs, ys = np.array(data["x"]) / sx, np.array(data["y"]) / sy
        ax.scatter(xs, ys, color=NAVY, s=40, alpha=0.85)
        for label, x, y in zip(data["labels"], xs, ys):
            ax.annotate(label, (x, y), xytext=(4, 3), textcoords="offset points", fontsize=7.5, color=GREY)
        ax.set_xlabel(f"{chart['x'].get('label', chart['x']['value'])} ({ux})" if ux else "", fontsize=9)
        ax.set_ylabel(f"{chart['y'].get('label', chart['y']['value'])} ({uy})" if uy else "", fontsize=9)
        return
    if kind == "line":
        largest = max((abs(v) for s in data["series"] for v in s["values"] if pd.notna(v)), default=0)
        scale, unit = axis_scale(form, largest)
        for j, s in enumerate(data["series"]):
            ax.plot(data["x"], np.array(s["values"], dtype=float) / scale, color=PALETTE[j % 8], linewidth=2,
                    marker="o", markersize=3, label=s["name"], linestyle="--" if j and not chart.get("color") else "-")
        if len(data["series"]) > 1:
            ax.legend(fontsize=8, frameon=False, ncol=4, loc="lower left", bbox_to_anchor=(0, 1.0))
    elif kind == "stacked_bar":
        largest = sum(max((abs(v) for v in s["values"]), default=0) for s in data["series"])
        scale, unit = axis_scale(form, largest)
        bottom = np.zeros(len(data["labels"]))
        for j, s in enumerate(data["series"]):
            vals = np.array(s["values"], dtype=float) / scale
            ax.bar(data["labels"], vals, bottom=bottom, color=PALETTE[j % 8], label=s["name"], width=0.75)
            bottom += vals
        ax.legend(fontsize=8, frameon=False, ncol=4, loc="lower left", bbox_to_anchor=(0, 1.0))
    else:
        largest = max((abs(v) for v in data["values"] if pd.notna(v)), default=0)
        scale, unit = axis_scale(form, largest)
        vals = np.array(data["values"], dtype=float) / scale
        if chart.get("orientation") == "h":
            ax.barh(data["labels"][::-1], vals[::-1], color=NAVY)
            ax.set_xlabel(unit, fontsize=9)
        else:
            ax.bar(data["labels"], vals, color=NAVY, width=0.6)
        unit = unit if chart.get("orientation") != "h" else ""
    if unit:
        ax.set_ylabel(unit, fontsize=9)
    labels = data.get("x") or data.get("labels")
    if kind != "bar" or chart.get("orientation") != "h":
        step = max(1, math.ceil(len(labels) / 8))
        ax.set_xticks(range(0, len(labels), step))
        ax.set_xticklabels(labels[::step], rotation=30 if len(labels) > 4 else 0, ha="right" if len(labels) > 4
                           else "center")


# ------------------------------------------------------------------ browser screenshot
def find_browser() -> str | None:
    candidates = [shutil.which(n) for n in ("msedge", "chrome", "google-chrome", "chromium")] + [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe"]
    return next((c for c in candidates if c and Path(c).exists()), None)


def browser_screenshot(html: Path, png: Path, width: int = 1280, height: int = 1900) -> Path | None:
    """Open the HTML in headless Edge or Chrome and save a screenshot. Returns None if no browser."""
    browser = find_browser()
    if not browser:
        return None
    png.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as profile:
        subprocess.run([browser, "--headless", "--disable-gpu", "--hide-scrollbars", "--no-first-run",
                        "--disable-extensions", f"--user-data-dir={profile}", "--virtual-time-budget=5000",
                        f"--window-size={width},{height}", f"--screenshot={png.resolve()}",
                        html.resolve().as_uri()], capture_output=True, timeout=120, check=False)
    return png if png.exists() else None


# ------------------------------------------------------------------ build
def build_dashboard(spec: dict, out: Path | None = None, max_mb: float | None = None) -> Build:
    """Validate, prepare, aggregate and write one dashboard. Raises SpecError before writing anything
    if the spec does not fit the data."""
    started = time.perf_counter()
    data = spec.get("data")
    if not isinstance(data, dict) or not data.get("file"):
        raise SpecError(["data.file: the spec must say which file to read"])
    source = resolve(spec, data["file"])
    raw = read_table(source, data.get("sheet"))
    forced = {k: v for k, v in (data.get("columns") or {}).items() if v in KINDS}
    kinds = infer_kinds(raw, data.get("date_column"), forced)
    problems = validate(spec, kinds)
    if problems:
        raise SpecError(problems)

    log = [f"Source: {source.name}" + (f" (sheet {data['sheet']})" if data.get("sheet") else "")
           + f", {len(raw):,} rows, {len(raw.columns)} columns"]
    df = prepare(raw, spec, kinds, log)
    used, _ = measures_needed(spec)
    for name in used:
        blanks = int(df[name].isna().sum())
        if blanks and name not in (spec.get("calculated") or {}):
            log.append(f"{name}: {blanks} blank value(s) in total are left out of sums and averages")
    cube, periods, year_ago, dim_values = build_cube(df, spec)
    build = Build(spec=spec, cube=cube, periods=periods, year_ago=year_ago, dim_values=dim_values, log=log)
    log.append(f"Rows used: {len(df):,}; periods: {len(periods)} ({periods[0]} to {periods[-1]})")
    log.append(f"Pre-aggregated to {len(cube):,} rows x {len([c for c in cube.columns if '|' in c])} measures "
               f"(dimensions: {', '.join(dim_values) or 'none'})")

    html, sizes = render_html(build, source.name)
    output = spec.get("output") or {}
    target = (out or resolve(spec, output.get("file", f"../output/{spec.get('_name', 'dashboard')}.html"))).resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(html, encoding="utf-8")
    build.html_path, build.html_bytes = target, target.stat().st_size
    mb = build.html_bytes / 1024 ** 2
    log.append(f"HTML: {target.name}, {mb:.2f} MB (chart library {sizes['plotly'] / 1024 ** 2:.2f} MB, "
               f"data {sizes['data'] / 1024:.0f} KB)")
    limit = max_mb if max_mb is not None else float(output.get("max_size_mb", DEFAULT_MAX_MB))
    if mb > limit:
        warning = (f"WARNING: the file is {mb:.2f} MB, above the {limit:g} MB limit. Fewer dropdowns or "
                   f"group-by columns, or a coarser date_grain, will make it smaller.")
        log.append(warning)
        build.warnings.append(warning)
    for k in kpi_results(build, default_state(build)):
        detail = " ".join(p for p in (k["change"], k["note"]) if p)
        log.append(f"KPI {k['label']}: {k['text']}" + (f" ({detail})" if detail != "n/a" else ""))
    log.append(f"Built in {time.perf_counter() - started:.1f} sec")
    target.with_name(target.stem + "_build_log.txt").write_text("\n".join(log) + "\n", encoding="utf-8")
    return build


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build a self-contained HTML dashboard from Excel or CSV.")
    parser.add_argument("--spec", nargs="+", help="YAML spec file(s); one HTML file per spec "
                                                  "(default: specs/sales_dashboard.yaml)")
    parser.add_argument("--data", type=Path, help="Excel or CSV file for auto mode (no spec needed)")
    parser.add_argument("--sheet", help="sheet name for --data (default: the first sheet)")
    parser.add_argument("--out", type=Path, help="output HTML path (one spec only)")
    parser.add_argument("--max-size-mb", type=float, help=f"warn above this file size (default {DEFAULT_MAX_MB:g})")
    parser.add_argument("--write-spec", type=Path, help="auto mode: also save the generated spec as YAML")
    parser.add_argument("--preview", type=Path, help="also save a static PNG preview of the default view")
    parser.add_argument("--screenshot", type=Path, help="also save a screenshot taken with headless Edge/Chrome")
    parser.add_argument("--check", action="store_true", help="validate the spec(s) only; build nothing")
    args = parser.parse_args(argv)

    if args.data:
        frame = read_table(args.data, args.sheet)
        specs = [auto_spec(frame, args.data, args.sheet)]
        if args.write_spec:
            args.write_spec.parent.mkdir(parents=True, exist_ok=True)
            args.write_spec.write_text(spec_as_yaml(specs[0], args.write_spec.parent), encoding="utf-8")
            print(f"Spec written to {args.write_spec} (edit it and build with --spec)")
    else:
        paths = [Path(p) for pattern in (args.spec or [str(DEFAULT_SPEC)]) for p in sorted(glob.glob(pattern))
                 or [pattern]]
        specs = []
        for path in paths:
            if not path.exists():
                print(f"Spec not found: {path}", file=sys.stderr)
                return 2
            specs.append(load_spec(path))

    status = 0
    for spec in specs:
        name = spec.get("_name", "dashboard")
        try:
            if args.check:
                data = spec.get("data") or {}
                raw = read_table(resolve(spec, data.get("file", "")), data.get("sheet"))
                forced = {k: v for k, v in (data.get("columns") or {}).items() if v in KINDS}
                problems = validate(spec, infer_kinds(raw, data.get("date_column"), forced))
                if problems:
                    raise SpecError(problems)
                print(f"{name}: spec OK")
                continue
            build = build_dashboard(spec, args.out if len(specs) == 1 else None, args.max_size_mb)
        except SpecError as error:
            print(f"{name}: the spec has {len(error.problems)} problem(s); nothing was built.\n{error}",
                  file=sys.stderr)
            status = 2
            continue
        print(f"\n== {name} ==")
        print("\n".join(build.log))
        print(f"Dashboard: {build.html_path}")
        if args.preview:
            target = args.preview if len(specs) == 1 else args.preview.with_name(f"{name}_preview.png")
            print(f"Preview:   {draw_preview(build, target)}")
        if args.screenshot:
            target = args.screenshot if len(specs) == 1 else args.screenshot.with_name(f"{name}_screenshot.png")
            shot = browser_screenshot(build.html_path, target)
            print(f"Screenshot: {shot}" if shot else "Screenshot skipped: no Edge or Chrome found")
    return status


if __name__ == "__main__":
    sys.exit(main())
