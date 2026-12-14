"""Tests for build_dashboard.py. Run with:  python -m pytest -q"""
import re
import subprocess
import sys
import tempfile
from pathlib import Path

import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import build_dashboard as bd  # noqa: E402

HERE = Path(__file__).resolve().parents[1]
SALES_SPEC = HERE / "specs" / "sales_dashboard.yaml"
EAST_SPEC = HERE / "specs" / "east_region_dashboard.yaml"


def small_spec(tmp_path: Path, **extra) -> dict:
    """Five rows that can be added up by hand (one cell has two rows, to test averages)."""
    rows = [
        ("2024-01-15", "North", 100, 60), ("2024-01-20", "South", 50, 30),
        ("2024-02-10", "North", 120, 70), ("2024-02-11", "South", 60, 40),
        ("2025-01-05", "North", 130, 70), ("2025-01-06", "North", 10, 5), ("2025-01-07", "South", 70, 35),
        ("2025-02-03", "North", 150, 90), ("2025-02-04", "South", 80, 40),
    ]
    path = tmp_path / "small.csv"
    pd.DataFrame(rows, columns=["date", "region", "revenue", "cost"]).to_csv(path, index=False)
    spec = {"title": "Small", "_base": str(tmp_path), "_name": "small",
            "data": {"file": "small.csv", "date_column": "date", "date_grain": "month"},
            "calculated": {"profit": "revenue - cost"},
            "filters": {"date_range": True, "dropdowns": ["region"]},
            "kpis": [{"label": "Revenue", "value": "revenue", "format": "inr", "compare": "previous_year"},
                     {"label": "Average", "value": "revenue", "agg": "mean", "format": "decimal",
                      "compare": "previous_period"},
                     {"label": "Margin", "value": "profit", "agg": "ratio", "per": "revenue", "format": "percent",
                      "compare": "previous_year"},
                     {"label": "Vs plan", "value": "revenue", "format": "inr", "target": 500}],
            "charts": [{"type": "bar", "title": "By region", "group_by": "region", "value": "revenue"}]}
    spec.update(extra)
    return spec


def test_indian_number_formats():
    assert bd.fmt(12345678.9, "inr") == "Rs 1,23,45,679"
    assert bd.fmt(1234567, "inr_lakh") == "Rs 12.35 L"
    assert bd.fmt(532_500_000, "inr_crore") == "Rs 53.25 Cr"
    assert bd.fmt(-19_100_000, "inr_auto") == "-Rs 1.91 Cr"
    assert bd.fmt(250_000, "inr_auto") == "Rs 2.50 L"
    assert bd.fmt(0.2345, "percent") == "23.4%"
    assert bd.fmt(4685691, "number") == "46,85,691"
    assert bd.fmt(float("nan"), "inr") == "n/a"


def test_calculated_columns_allow_only_column_arithmetic():
    df = pd.DataFrame({"Revenue": [100.0, 50.0], "Target Revenue": [80.0, 0.0]})
    tree, quoted, names = bd.parse_expression("(Revenue - `Target Revenue`) / `Target Revenue` * 100")
    assert names == {"Revenue", "Target Revenue"}
    result = bd.evaluate(tree, quoted, df)
    assert result.iloc[0] == pytest.approx(25.0)
    assert pd.isna(result.iloc[1])                       # division by zero becomes blank, not infinity
    for unsafe, reason in [("__import__('os').system('dir')", "function call"),
                           ("Revenue.sum()", "function call"), ("Revenue ** 2", "**"),
                           ("Revenue > 5", "comparison"), ("Revenue +", "not a valid expression")]:
        with pytest.raises(ValueError, match=re.escape(reason)):
            bd.parse_expression(unsafe)


def test_validator_lists_every_problem_before_building(tmp_path):
    spec = small_spec(tmp_path)
    spec["kpis"] += [{"label": "Typo", "value": "revenu"},
                     {"label": "Bad agg", "value": "revenue", "agg": "median"}]
    spec["charts"] += [{"type": "bar", "title": "Missing calc", "group_by": "region", "value": "net_margin"},
                       {"type": "donut", "title": "Shares", "group_by": "region", "value": "revenue", "agg": "mean"},
                       {"type": "piechart", "title": "Wrong type"}]
    spec["calculated"]["bad"] = "revenue * discount"
    spec["chart"] = []
    out = tmp_path / "never.html"
    with pytest.raises(bd.SpecError) as error:
        bd.build_dashboard(spec, out=out)
    text = str(error.value)
    assert "'revenu' is not a column in the data or a calculated column (did you mean 'revenue'?)" in text
    assert "aggregation 'median' must be one of" in text
    assert "charts[2] 'Missing calc': 'net_margin' is not a column" in text
    assert "aggregation must be sum or count, not 'mean'" in text
    assert "type 'piechart' must be one of" in text
    assert "calculated 'bad': 'discount' is not a column" in text
    assert "unknown setting 'chart' (did you mean 'charts'?)" in text
    assert len(error.value.problems) == 7
    assert not out.exists()                               # nothing was built


def test_aggregations_match_hand_computed_numbers(tmp_path):
    build = bd.build_dashboard(small_spec(tmp_path), out=tmp_path / "small.html")
    assert len(build.periods) == 14                       # Jan 2024 to Feb 2025, empty months kept
    jan25 = build.periods.index("Jan 2025")
    state = {"start": jan25, "end": jan25 + 1, "filters": {}}
    revenue, average, margin, plan = bd.kpi_results(build, state)
    assert revenue["value"] == 440                        # 130 + 10 + 70 + 150 + 80
    assert revenue["base"] == 330                         # Jan-Feb 2024: 100 + 50 + 120 + 60
    assert revenue["change"] == "+33.3%"
    assert average["value"] == pytest.approx(88.0)        # 440 / 5 rows (not the mean of cell means, 92.5)
    assert average["change"] == "n/a"                     # Nov-Dec 2024 has no data: no comparison is invented
    assert margin["value"] == pytest.approx(200 / 440)    # (440 - 240) / 440
    assert margin["text"] == "45.5%"
    assert margin["change"] == "+6.1 pts"                 # last year: (330 - 200) / 330 = 39.4%
    assert plan["change"] == "88.0% of target (Rs 500)"
    north = bd.kpi_results(build, {**state, "filters": {"region": "North"}})[0]
    assert north["value"] == 290                          # 130 + 10 + 150


def test_charts_group_sort_and_cut_to_top_n(tmp_path):
    build = bd.build_dashboard(small_spec(tmp_path), out=tmp_path / "small.html")
    everything = {"start": 0, "end": len(build.periods) - 1, "filters": {}}
    bar = bd.chart_data(build, {"type": "bar", "group_by": "region", "value": "revenue"}, everything)
    assert bar == {"labels": ["North", "South"], "values": [510.0, 260.0]}
    low_first = bd.chart_data(build, {"type": "bar", "group_by": "region", "value": "revenue",
                                      "sort": "value_asc", "top_n": 1}, everything)
    assert low_first == {"labels": ["South"], "values": [260.0]}
    trend = bd.chart_data(build, {"type": "line", "value": "revenue"}, everything)
    assert trend["series"][0]["values"][:2] == [150.0, 180.0]
    table = bd.chart_data(build, {"type": "table", "group_by": ["region"], "columns": [
        {"value": "revenue", "format": "inr"}, {"value": "profit", "agg": "ratio", "per": "revenue",
                                                 "format": "percent"}]}, everything)
    assert table["rows"] == [["North", "Rs 510", "42.2%"], ["South", "Rs 260", "44.2%"]]


def test_html_is_self_contained(tmp_path):
    build = bd.build_dashboard(bd.load_spec(EAST_SPEC), out=tmp_path / "east.html")
    html = build.html_path.read_text(encoding="utf-8")
    tags = re.findall(r"<(?:script|link|img|iframe)\b[^>]*>", html, flags=re.I)
    assert tags and not [t for t in tags if re.search(r"\b(src|href)\s*=", t, flags=re.I)]
    # the page outside the inline scripts has no web address at all; the only URLs left are text
    # inside the Plotly library (map credits, its logo link), which this dashboard never loads
    markup = re.sub(r"<script\b[^>]*>.*?</script>", "", html, flags=re.I | re.S)
    assert not re.search(r"https?:|//cdn", markup, flags=re.I)
    assert html.lower().count("</script") == 3            # plotly, data, dashboard script: nothing broke out
    assert "Kolkata" in html and "Mumbai" not in html     # keep_only: other regions are not in the file


def test_auto_mode_on_a_file_it_has_never_seen(tmp_path):
    days = pd.date_range("2026-01-01", periods=60, freq="D")
    clinic = pd.DataFrame({
        "Visit No": range(1001, 1061),
        "Visit Date": days.strftime("%d-%b-%Y"),
        "Department": ["Cardiology", "Ortho", "General", "Paediatrics"] * 15,
        "Doctor": [f"Dr {n}" for n in range(60)],
        "Bill Amount": [1500 + 25 * i for i in range(60)],
        "Stay Days": [i % 4 for i in range(60)],
    })
    path = tmp_path / "clinic_visits.csv"
    clinic.to_csv(path, index=False)
    spec = bd.auto_spec(pd.read_csv(path), path)
    assert spec["data"]["date_column"] == "Visit Date" and spec["data"]["date_grain"] == "day"
    assert spec["filters"]["dropdowns"] == ["Department"]
    assert [k.get("value") for k in spec["kpis"]] == [None, "Bill Amount", "Stay Days"]   # Visit No is an ID
    assert spec["kpis"][2]["agg"] == "mean"
    assert {c["type"] for c in spec["charts"]} == {"line", "stacked_bar", "donut", "table"}
    assert bd.main(["--data", str(path), "--out", str(tmp_path / "auto.html"),
                    "--write-spec", str(tmp_path / "auto.yaml")]) == 0
    assert (tmp_path / "auto.html").stat().st_size > 1_000_000
    assert bd.main(["--check", "--spec", str(tmp_path / "auto.yaml")]) == 0       # the saved spec is valid


def test_end_to_end_sample_build(tmp_path, capsys):
    assert bd.main(["--spec", str(SALES_SPEC), "--out", str(tmp_path / "sales.html"),
                    "--preview", str(tmp_path / "preview.png")]) == 0
    printed = capsys.readouterr().out
    assert "Revenue: 3 value(s) are not numbers ('TBC')" in printed
    assert "Month: 2 row(s) have a blank or unreadable date and are left out" in printed
    assert (tmp_path / "sales_build_log.txt").exists() and (tmp_path / "preview.png").exists()
    assert (tmp_path / "sales.html").stat().st_size < 6 * 1024 ** 2

    # the headline KPI against a plain pandas calculation on the workbook
    raw = pd.read_excel(HERE / "data" / "sales_monthly.xlsx", sheet_name="Sales")
    raw["Revenue"] = pd.to_numeric(raw["Revenue"], errors="coerce")
    months = pd.to_datetime(raw["Month"])
    last_12 = raw[(months >= "2025-04-01") & (months <= "2026-03-01")]["Revenue"].sum()
    assert f"KPI Revenue: {bd.fmt(last_12, 'inr_crore')}" in printed


def test_browser_shows_the_same_kpis_as_python(tmp_path):
    """Open the file in headless Edge/Chrome and read the KPI cards the JavaScript filled in."""
    browser = bd.find_browser()
    if not browser:
        pytest.skip("no Edge or Chrome on this machine")
    build = bd.build_dashboard(bd.load_spec(SALES_SPEC), out=tmp_path / "sales.html")
    with tempfile.TemporaryDirectory() as profile:
        dom = subprocess.run([browser, "--headless", "--disable-gpu", "--no-first-run", f"--user-data-dir={profile}",
                              "--virtual-time-budget=5000", "--dump-dom", build.html_path.as_uri()],
                             capture_output=True, text=True, encoding="utf-8", timeout=120).stdout
    shown = re.findall(r'class="kpi-value">([^<]*)<', dom)
    changes = re.findall(r'class="kpi-change[^"]*">([^<]*)<', dom)
    expected = bd.kpi_results(build, bd.default_state(build))
    assert shown == [k["text"] for k in expected]
    assert changes == [f"{k['change']} {k['note']}".strip() for k in expected]
