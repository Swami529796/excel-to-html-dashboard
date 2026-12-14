/* Dashboard script. Reads the pre-aggregated table embedded in this page, applies the
   filters and redraws every KPI card and chart. Nothing is fetched from the network.
   The aggregation rules are the same as in build_dashboard.py (collapse, metric,
   grouped, chart_data, kpi_results), so the browser and the PNG preview agree. */
(function () {
  "use strict";
  var D = JSON.parse(document.getElementById("dash-data").textContent);
  var C = D.cube, S = D.spec, DATE = D.dateColumn, N = C.p.length;
  var MKEYS = Object.keys(C.m);
  var state = { start: D.state.start, end: D.state.end, filters: Object.assign({}, D.state.filters) };

  // ------------------------------------------------------------ number formats (as fmt() in Python)
  function indian(v, d) {
    var text = Math.abs(v).toFixed(d || 0), parts = text.split("."), whole = parts[0];
    if (whole.length > 3) {
      whole = whole.slice(0, -3).replace(/\B(?=(\d{2})+(?!\d))/g, ",") + "," + whole.slice(-3);
    }
    var sign = v < 0 && parseFloat(text) !== 0 ? "-" : "";
    return sign + whole + (parts[1] ? "." + parts[1] : "");
  }
  function fmt(v, kind) {
    if (v === null || v === undefined || !isFinite(v)) return "n/a";
    kind = kind || "number";
    if (kind === "inr_auto") kind = Math.abs(v) >= 1e7 ? "inr_crore" : Math.abs(v) >= 1e5 ? "inr_lakh" : "inr";
    var sign = v < 0 ? "-" : "";
    if (kind === "inr") return sign + "Rs " + indian(Math.abs(v));
    if (kind === "inr_lakh") return sign + "Rs " + indian(Math.abs(v) / 1e5, 2) + " L";
    if (kind === "inr_crore") return sign + "Rs " + indian(Math.abs(v) / 1e7, 2) + " Cr";
    if (kind === "percent") return (v * 100).toFixed(1) + "%";
    if (kind === "decimal") return indian(v, 2);
    return indian(v);
  }
  function axisScale(kind, largest) {
    if (kind === "inr_auto") kind = largest >= 1e7 ? "inr_crore" : largest >= 1e5 ? "inr_lakh" : "inr";
    return { inr: [1, "Rs"], inr_lakh: [1e5, "Rs lakh"], inr_crore: [1e7, "Rs crore"], percent: [0.01, "%"] }[kind]
      || [1, ""];
  }

  // ------------------------------------------------------------ selecting and aggregating
  function dimLabel(name, i) { return D.dimValues[name][C.dims[name][i]]; }
  function matches(i, filters) {
    for (var name in filters) {
      if (filters[name] && filters[name] !== "All" && dimLabel(name, i) !== filters[name]) return false;
    }
    return true;
  }
  function select(periods, filters) {
    var wanted = {}, out = [];
    periods.forEach(function (p) { wanted[p] = true; });
    for (var i = 0; i < N; i++) if (wanted[C.p[i]] && matches(i, filters)) out.push(i);
    return out;
  }
  function span(a, b) { var out = []; for (var p = a; p <= b; p++) out.push(p); return out; }
  function collapse(rows) {
    var acc = { _n: 0 };
    MKEYS.forEach(function (k) { acc[k] = /\|(min|max)$/.test(k) ? null : 0; });
    rows.forEach(function (i) {
      acc._n += C.n[i];
      MKEYS.forEach(function (k) {
        var v = C.m[k][i];
        if (v === null) return;
        if (/\|min$/.test(k)) acc[k] = acc[k] === null ? v : Math.min(acc[k], v);
        else if (/\|max$/.test(k)) acc[k] = acc[k] === null ? v : Math.max(acc[k], v);
        else acc[k] += v;
      });
    });
    return acc;
  }
  function metricOf(acc, m) {
    var agg = m.agg || "sum", v = m.value;
    if (agg === "count") return v ? acc[v + "|cnt"] : acc._n;
    var total = acc[v + "|sum"], count = acc[v + "|cnt"];
    if (!(count > 0)) return NaN;
    if (agg === "sum") return total;
    if (agg === "mean") return total / count;
    if (agg === "min" || agg === "max") return acc[v + "|" + agg] === null ? NaN : acc[v + "|" + agg];
    var per = acc[m.per + "|sum"];
    return per ? total / per : NaN;
  }
  function one(rows, m) { return rows.length ? metricOf(collapse(rows), m) : NaN; }
  function labelOf(i, by) {
    return by.map(function (b) { return b === DATE ? D.periods[C.p[i]] : dimLabel(b, i); }).join(" | ");
  }
  function grouped(rows, by, m, sort, topN) {
    var groups = {}, order = [];
    rows.forEach(function (i) {
      var key = by.map(function (b) { return b === DATE ? "p" + C.p[i] : C.dims[b][i]; }).join("\u0001");
      if (!(key in groups)) { groups[key] = []; order.push(key); }
      groups[key].push(i);
    });
    var list = order.map(function (k) {
      var first = groups[k][0];
      return { key: k, label: labelOf(first, by), period: C.p[first], value: metricOf(collapse(groups[k]), m) };
    });
    if (by.length === 1 && by[0] === DATE) list.sort(function (a, b) { return a.period - b.period; });
    else if (sort === "label") list.sort(function (a, b) { return a.label < b.label ? -1 : a.label > b.label ? 1 : 0; });
    else {
      var dir = sort === "value_asc" ? 1 : -1;
      list.sort(function (a, b) {
        var an = isFinite(a.value), bn = isFinite(b.value);
        if (!an || !bn) return an === bn ? 0 : an ? -1 : 1;
        return dir * (a.value - b.value);
      });
    }
    return topN ? list.slice(0, topN) : list;
  }
  function lookup(list) { var out = {}; list.forEach(function (g) { out[g.key] = g.value; }); return out; }
  function metricsOf(chart) {
    var found = [chart];
    (chart.also || []).forEach(function (col) {
      found.push({ value: col, agg: chart.agg || "sum", format: chart.format });
    });
    return found;
  }
  function asList(by) { return Array.isArray(by) ? by : [by]; }

  // ------------------------------------------------------------ KPI cards
  function changeText(kpi, value, base) {
    if (!isFinite(value) || !isFinite(base) || base === 0) return ["n/a", ""];
    var better = kpi.higher_is_better === false ? -1 : 1;
    if (kpi.target !== undefined && kpi.target !== null) {
      var pct = value / base * 100;
      return [pct.toFixed(1) + "% of target (" + fmt(base, kpi.format) + ")", (pct - 100) * better >= 0 ? "up" : "down"];
    }
    var delta = kpi.format === "percent" ? (value - base) * 100 : (value / base - 1) * 100;
    var text = (delta >= 0 ? "+" : "") + delta.toFixed(1) + (kpi.format === "percent" ? " pts" : "%");
    return [text, delta * better >= 0 ? "up" : "down"];
  }
  function drawKpis(current) {
    (S.kpis || []).forEach(function (kpi, k) {
      var card = document.getElementById("kpi-" + k);
      var value = one(current, kpi), base = NaN, note = "";
      if (kpi.compare === "previous_period") {
        var len = state.end - state.start + 1;
        if (state.start - len >= 0) base = one(select(span(state.start - len, state.start - 1), state.filters), kpi);
        note = "vs previous period";
      } else if (kpi.compare === "previous_year") {
        var earlier = span(state.start, state.end).map(function (p) { return D.yearAgo[p]; });
        if (Math.min.apply(null, earlier) >= 0) base = one(select(earlier, state.filters), kpi);
        note = "vs last year";
      } else if (kpi.target !== undefined && kpi.target !== null) {
        base = typeof kpi.target === "number" ? kpi.target : one(current, { value: kpi.target, agg: "sum" });
      }
      var change = changeText(kpi, value, base);
      card.querySelector(".kpi-value").textContent = fmt(value, kpi.format);
      var line = card.querySelector(".kpi-change");
      line.textContent = note || change[0] !== "n/a" ? (change[0] + " " + note).trim() : "";
      line.className = "kpi-change " + change[1];
    });
  }

  // ------------------------------------------------------------ charts
  var LAYOUT = {
    margin: { l: 58, r: 14, t: 30, b: 46 }, height: 320, bargap: 0.3, paper_bgcolor: "rgba(0,0,0,0)",
    plot_bgcolor: "rgba(0,0,0,0)", colorway: D.palette, hovermode: "closest",
    font: { family: "Segoe UI, Roboto, Arial, sans-serif", size: 12, color: "#333" },
    legend: { orientation: "h", x: 0, y: 1.0, yanchor: "bottom" },
    xaxis: { automargin: true, gridcolor: "#E8ECF0" }, yaxis: { automargin: true, gridcolor: "#E8ECF0", zeroline: false }
  };
  var CONFIG = { displaylogo: false, responsive: true, modeBarButtonsToRemove: ["lasso2d", "select2d"] };

  function layout(extra) { return Object.assign(JSON.parse(JSON.stringify(LAYOUT)), extra || {}); }
  function largest(values) {
    return values.reduce(function (a, v) { return isFinite(v) ? Math.max(a, Math.abs(v)) : a; }, 0);
  }
  function scaled(values, s) { return values.map(function (v) { return isFinite(v) ? v / s : null; }); }
  function fmtAll(values, kind) { return values.map(function (v) { return fmt(v, kind); }); }

  function drawChart(chart, el, rows) {
    if (!rows.length) { Plotly.purge(el); el.innerHTML = '<p class="empty">No data for this selection</p>'; return; }
    if (el.querySelector(".empty")) el.innerHTML = "";
    var kind = chart.type, form = chart.format || "number", by = asList(chart.group_by), traces = [], lay = layout();
    if (kind === "table") return drawTable(chart, el, rows, by);
    if (kind === "line") {
      var periods = span(state.start, state.end), x = periods.map(function (p) { return D.periods[p]; });
      var series = [];
      if (chart.color) {
        grouped(rows, [chart.color], chart, "value_desc", 8).forEach(function (g) {
          var part = rows.filter(function (i) { return dimLabel(chart.color, i) === g.label; });
          var byP = lookup(grouped(part, [DATE], chart));
          series.push({ name: g.label, values: periods.map(function (p) { return byP["p" + p]; }) });
        });
      } else {
        metricsOf(chart).forEach(function (m) {
          var byP = lookup(grouped(rows, [DATE], m));
          series.push({ name: m.value, values: periods.map(function (p) { return byP["p" + p]; }) });
        });
      }
      var sc = axisScale(form, Math.max.apply(null, series.map(function (s) { return largest(s.values); })));
      series.forEach(function (s, j) {
        traces.push({ type: "scatter", mode: "lines+markers", name: s.name, x: x, y: scaled(s.values, sc[0]),
          customdata: fmtAll(s.values, form), marker: { size: 5 },
          line: { width: 2.2, dash: j && !chart.color ? "dash" : "solid" },
          hovertemplate: "%{x}<br>" + s.name + ": %{customdata}<extra></extra>" });
      });
      lay.yaxis.title = { text: sc[1] };
    } else if (kind === "bar" || kind === "pie" || kind === "donut") {
      var top = chart.top_n || (kind === "bar" ? null : 6);
      var groups = grouped(rows, by, chart, chart.sort || "value_desc");
      var labels = groups.map(function (g) { return g.label; }), values = groups.map(function (g) { return g.value; });
      if (top && groups.length > top) {
        if (kind === "bar") { labels = labels.slice(0, top); values = values.slice(0, top); }
        else {
          var rest = values.slice(top - 1).reduce(function (a, v) { return a + (isFinite(v) ? v : 0); }, 0);
          labels = labels.slice(0, top - 1).concat(["Other"]); values = values.slice(0, top - 1).concat([rest]);
        }
      }
      if (kind === "bar") {
        var s1 = axisScale(form, largest(values)), h = chart.orientation === "h";
        traces.push({ type: "bar", orientation: h ? "h" : "v", x: h ? scaled(values, s1[0]) : labels,
          y: h ? labels : scaled(values, s1[0]), marker: { color: D.palette[0] }, customdata: fmtAll(values, form),
          hovertemplate: (h ? "%{y}" : "%{x}") + ": %{customdata}<extra></extra>" });
        if (h) { lay.yaxis.autorange = "reversed"; lay.xaxis.title = { text: s1[1] }; lay.height = Math.max(310, 26 * labels.length + 70); }
        else lay.yaxis.title = { text: s1[1] };
      } else {
        traces.push({ type: "pie", labels: labels, values: values, hole: kind === "donut" ? 0.48 : 0, sort: false,
          direction: "clockwise", textinfo: "percent", marker: { colors: D.palette },
          customdata: fmtAll(values, form), hovertemplate: "%{label}: %{customdata} (%{percent})<extra></extra>" });
        lay.legend = { orientation: "v", x: 1, y: 0.5 };
      }
    } else if (kind === "stacked_bar") {
      var xs = grouped(rows, by, chart, chart.sort || "value_desc", chart.top_n);
      var stacks = grouped(rows, [chart.color], chart, "value_desc");
      var total = largest(xs.map(function (g) { return g.value; }));
      var s2 = axisScale(form, total);
      stacks.forEach(function (st) {
        var part = rows.filter(function (i) { return dimLabel(chart.color, i) === st.label; });
        var vals = lookup(grouped(part, by, chart)), ys = xs.map(function (g) { return vals[g.key] || 0; });
        traces.push({ type: "bar", name: st.label, x: xs.map(function (g) { return g.label; }), y: scaled(ys, s2[0]),
          customdata: fmtAll(ys, form), hovertemplate: "%{x}<br>" + st.label + ": %{customdata}<extra></extra>" });
      });
      lay.barmode = "stack";
      lay.yaxis.title = { text: s2[1] };
    } else if (kind === "scatter") {
      var gx = grouped(rows, by, chart.x, "label"), gy = lookup(grouped(rows, by, chart.y, "label"));
      var vx = gx.map(function (g) { return g.value; }), vy = gx.map(function (g) { return gy[g.key]; });
      var fx = chart.x.format || "number", fy = chart.y.format || "number";
      var sx = axisScale(fx, largest(vx)), sy = axisScale(fy, largest(vy));
      traces.push({ type: "scatter", mode: "markers+text", x: scaled(vx, sx[0]), y: scaled(vy, sy[0]),
        text: gx.map(function (g) { return g.label; }), textposition: "top center", textfont: { size: 10, color: "#595959" },
        marker: { size: 11, color: D.palette[0], opacity: 0.85 },
        customdata: gx.map(function (g, k) { return [fmt(vx[k], fx), fmt(vy[k], fy)]; }),
        hovertemplate: "%{text}<br>" + (chart.x.label || chart.x.value) + ": %{customdata[0]}<br>" +
          (chart.y.label || chart.y.value) + ": %{customdata[1]}<extra></extra>" });
      lay.xaxis.title = { text: (chart.x.label || chart.x.value) + (sx[1] ? " (" + sx[1] + ")" : "") };
      lay.yaxis.title = { text: (chart.y.label || chart.y.value) + (sy[1] ? " (" + sy[1] + ")" : "") };
    }
    Plotly.react(el, traces, lay, CONFIG);
  }

  function drawTable(chart, el, rows, by) {
    var cols = chart.columns, first = grouped(rows, by, cols[0], chart.sort || "value_desc", chart.top_n);
    var rest = cols.map(function (c) { return lookup(grouped(rows, by, c)); });
    var esc = function (t) { return String(t).replace(/[&<>"]/g, function (ch) { return "&#" + ch.charCodeAt(0) + ";"; }); };
    var html = '<div class="table-wrap"><table><thead><tr>' + by.map(function (b) { return "<th>" + esc(b) + "</th>"; }).join("")
      + cols.map(function (c) { return "<th>" + esc(c.label || c.value) + "</th>"; }).join("") + "</tr></thead><tbody>";
    first.forEach(function (g) {
      html += "<tr>" + g.label.split(" | ").map(function (t) { return "<td>" + esc(t) + "</td>"; }).join("")
        + cols.map(function (c, k) { return "<td>" + esc(fmt(rest[k][g.key], c.format)) + "</td>"; }).join("") + "</tr>";
    });
    el.className = "chart is-table";
    el.innerHTML = html + "</tbody></table></div>";
  }

  // ------------------------------------------------------------ filters
  function fillSelect(sel, values, chosen) {
    sel.innerHTML = "";
    values.forEach(function (v, k) {
      var opt = document.createElement("option");
      opt.value = typeof v === "string" ? v : k; opt.textContent = typeof v === "string" ? v : D.periods[k];
      sel.appendChild(opt);
    });
    sel.value = chosen;
  }
  function syncFilters() {
    var start = document.getElementById("f-start"), end = document.getElementById("f-end");
    if (start) { start.value = state.start; end.value = state.end; }
    Array.prototype.forEach.call(document.querySelectorAll(".f-dim"), function (sel) {
      sel.value = state.filters[sel.getAttribute("data-column")] || "All";
    });
  }
  function setUpFilters() {
    var start = document.getElementById("f-start"), end = document.getElementById("f-end");
    if (start) {
      var all = D.periods.map(function (_, k) { return k; });
      fillSelect(start, all, state.start);
      fillSelect(end, all, state.end);
      [start, end].forEach(function (sel) {
        sel.addEventListener("change", function () {
          var a = +start.value, b = +end.value;
          state.start = Math.min(a, b); state.end = Math.max(a, b);
          syncFilters(); redraw();
        });
      });
    }
    Array.prototype.forEach.call(document.querySelectorAll(".f-dim"), function (sel) {
      var col = sel.getAttribute("data-column");
      fillSelect(sel, ["All"].concat(D.dimValues[col]), state.filters[col] || "All");
      sel.addEventListener("change", function () { state.filters[col] = sel.value; redraw(); });
    });
    document.getElementById("f-reset").addEventListener("click", function () {
      state = { start: D.state.start, end: D.state.end, filters: Object.assign({}, D.state.filters) };
      syncFilters(); redraw();
    });
  }

  function redraw() {
    var current = select(span(state.start, state.end), state.filters);
    var count = current.reduce(function (a, i) { return a + C.n[i]; }, 0);
    var parts = [];
    for (var k in state.filters) if (state.filters[k] && state.filters[k] !== "All") parts.push(k + " = " + state.filters[k]);
    document.getElementById("showing").textContent = "Showing " + (DATE ? D.periods[state.start] + " to " + D.periods[state.end] : "all rows")
      + (parts.length ? ", " + parts.join(", ") : "") + " (" + fmt(count, "number") + " source rows)";
    drawKpis(current);
    (S.charts || []).forEach(function (chart, k) { drawChart(chart, document.getElementById("chart-" + k), current); });
  }

  setUpFilters();
  redraw();
})();
