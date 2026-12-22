#!/usr/bin/env python3
"""
Grant Summary Plot Generator

Reads the combined Excel output from grantProcessor.py and generates
presentation-ready summary plots in PNG, PDF, and interactive HTML.

Usage:
    python plotGrantSummary.py COE-Combined-Q1.xlsx
    python plotGrantSummary.py COE-Combined-Q1.xlsx --top 10 --format png
    python plotGrantSummary.py COE-Combined-Q1.xlsx --format html -o plots/
"""

import argparse
import csv
import json
import sys
from pathlib import Path

import openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages
import plotly.graph_objects as go

from grantProcessor import DEPT_COLORS


def hexToRgb(hexStr):
    """Convert a 6-char hex string (no #) to an (r, g, b) tuple scaled 0-1."""
    r = int(hexStr[0:2], 16) / 255
    g = int(hexStr[2:4], 16) / 255
    b = int(hexStr[4:6], 16) / 255
    return (r, g, b)


def hexToPlotly(hexStr):
    """Convert a 6-char hex string to a plotly-compatible '#RRGGBB' string."""
    return f"#{hexStr}"


def deptColor(dept, forPlotly=False):
    """Return the color for a department abbreviation."""
    hexStr = DEPT_COLORS.get(dept, "555555")
    if forPlotly:
        return hexToPlotly(hexStr)
    return hexToRgb(hexStr)


def readCombinedData(filePath):
    """Read the Combined sheet from the output Excel file.

    Returns a list of dicts with keys: department, name, funds, percentage,
    indirect, campus, ovcr, coe, dept. If per-quarter columns exist,
    also includes q1-q4. If a FiscalYear column is present (multi-file mode),
    includes fiscalYear. The Total row is excluded.
    """
    wb = openpyxl.load_workbook(filePath, data_only=True)
    ws = wb["Combined"]

    # Detect FiscalYear column (multi-file mode)
    hasFy = str(ws.cell(row=1, column=1).value or "").strip() == "FiscalYear"
    co = 1 if hasFy else 0  # column offset

    # Check if per-quarter columns exist
    hasQuarters = (ws.cell(row=1, column=10 + co).value or "").startswith("Q1")

    rows = []
    skipped = []
    for rowNum in range(2, ws.max_row + 1):
        name = ws.cell(row=rowNum, column=2 + co).value
        if name is None or (isinstance(name, str) and name.strip() == "Total"):
            continue
        department = ws.cell(row=rowNum, column=1 + co).value
        if department is None:
            skipped.append((rowNum, str(name).strip()))
            continue

        funds = ws.cell(row=rowNum, column=3 + co).value or 0
        percentage = ws.cell(row=rowNum, column=4 + co).value or 0
        indirect = ws.cell(row=rowNum, column=5 + co).value or 0
        campus = ws.cell(row=rowNum, column=6 + co).value or 0
        ovcr = ws.cell(row=rowNum, column=7 + co).value or 0
        coe = ws.cell(row=rowNum, column=8 + co).value or 0
        dept = ws.cell(row=rowNum, column=9 + co).value or 0

        row = {
            "department": str(department).strip(),
            "name": str(name).strip(),
            "funds": float(funds),
            "percentage": float(percentage),
            "indirect": float(indirect),
            "campus": float(campus),
            "ovcr": float(ovcr),
            "coe": float(coe),
            "dept": float(dept),
        }

        if hasFy:
            fyVal = ws.cell(row=rowNum, column=1).value
            row["fiscalYear"] = str(fyVal).strip() if fyVal else "Unknown"

        if hasQuarters:
            row["q1"] = float(ws.cell(row=rowNum, column=10 + co).value or 0)
            row["q2"] = float(ws.cell(row=rowNum, column=11 + co).value or 0)
            row["q3"] = float(ws.cell(row=rowNum, column=12 + co).value or 0)
            row["q4"] = float(ws.cell(row=rowNum, column=13 + co).value or 0)

        rows.append(row)

    wb.close()

    if skipped:
        print(f"Warning: {len(skipped)} row(s) skipped (missing department) and will not appear in the dashboard:")
        for rowNum, name in skipped:
            print(f"  Row {rowNum}: {name!r}")

    print(f"Loaded {len(rows)} investigators from {Path(filePath).name}"
          + (f" ({len(skipped)} skipped)" if skipped else "") + ".")

    return rows


def readFacultyGroups(csvPath):
    """Read facultyGroups.csv and return {groupName: [names]}.

    Each data line is 'Last, First,Group'. The group is taken from the last
    comma, so names keep their own comma; group names cannot contain commas.
    An investigator in several groups gets one line per group. Names must
    match the grant data exactly. Lines starting with # and the header row
    are ignored. Groups keep the order they first appear in the file.
    Returns {} if the file does not exist.
    """
    path = Path(csvPath)
    if not path.exists():
        return {}
    groups = {}
    with open(path, encoding="utf-8") as f:
        for lineNum, line in enumerate(f, start=1):
            val = line.strip()
            if not val or val.startswith("#") or val.lower().startswith("name,"):
                continue
            name, _, group = val.rpartition(",")
            name, group = name.strip(), group.strip()
            if not name or not group:
                print(f"Warning: {path.name} line {lineNum} skipped: {val!r}")
                continue
            members = groups.setdefault(group, [])
            if name not in members:
                members.append(name)
    return groups


def readFacultyAppointments(csvPath):
    """Read facultyAppointments.csv and return {name: appointmentPercent}.

    Each data line is 'Last, First,percent', where percent is the share of a
    full appointment (1 to 100) the investigator holds in the reporting unit.
    The percent is taken from the last comma, so names keep their own comma.
    Lines starting with # and the header row are ignored. Lines whose percent
    is missing or outside (0, 100] are skipped with a warning.
    Returns {} if the file does not exist.
    """
    path = Path(csvPath)
    if not path.exists():
        return {}
    appointments = {}
    with open(path, encoding="utf-8") as f:
        for lineNum, line in enumerate(f, start=1):
            val = line.strip()
            if not val or val.startswith("#") or val.lower().startswith("name,"):
                continue
            name, _, pctText = val.rpartition(",")
            try:
                pct = float(pctText)
            except ValueError:
                pct = None
            if not name.strip() or pct is None or not 0 < pct <= 100:
                print(f"Warning: {path.name} line {lineNum} skipped: {val!r}")
                continue
            appointments[name.strip()] = pct
    return appointments


def formatDollars(value):
    """Format a number as a dollar string."""
    if abs(value) >= 1_000_000:
        return f"${value / 1_000_000:,.1f}M"
    if abs(value) >= 1_000:
        return f"${value / 1_000:,.0f}K"
    return f"${value:,.0f}"


def plotTopInvestigators(data, topN=20):
    """Create top-N investigators horizontal bar chart.

    Returns (matplotlibFig, plotlyFig).
    """
    sorted_data = sorted(data, key=lambda r: r["funds"], reverse=True)[:topN]
    # Reverse for horizontal bar chart (top item at top)
    sorted_data = sorted_data[::-1]

    names = [f"{r['name']} ({r['department']})" for r in sorted_data]
    funds = [r["funds"] for r in sorted_data]
    colors = [deptColor(r["department"]) for r in sorted_data]
    plotlyColors = [deptColor(r["department"], forPlotly=True) for r in sorted_data]

    # --- Matplotlib ---
    figHeight = max(6, topN * 0.35)
    fig, ax = plt.subplots(figsize=(12, figHeight))
    bars = ax.barh(range(len(names)), funds, color=colors)
    ax.set_yticks(range(len(names)))
    ax.set_yticklabels(names, fontsize=9)
    ax.set_xlabel("Expenditures ($)")
    ax.set_title(f"Top {topN} Investigators by Expenditures")
    ax.xaxis.set_major_formatter(plt.FuncFormatter(lambda x, _: formatDollars(x)))
    ax.invert_yaxis()
    fig.tight_layout()

    # --- Plotly ---
    pFig = go.Figure(go.Bar(
        y=names[::-1],
        x=funds[::-1],
        orientation="h",
        marker_color=plotlyColors[::-1],
        text=[formatDollars(f) for f in funds[::-1]],
        textposition="outside",
    ))
    pFig.update_layout(
        title=f"Top {topN} Investigators by Expenditures",
        xaxis_title="Expenditures ($)",
        height=max(500, topN * 30),
        margin=dict(l=250),
        yaxis=dict(autorange="reversed"),
    )

    return fig, pFig


def plotDeptTotals(data):
    """Create department totals vertical bar chart.

    Returns (matplotlibFig, plotlyFig).
    """
    # Aggregate by department
    deptTotals = {}
    for r in data:
        dept = r["department"]
        deptTotals[dept] = deptTotals.get(dept, 0) + r["funds"]

    # Sort descending
    sorted_depts = sorted(deptTotals.items(), key=lambda x: x[1], reverse=True)
    depts = [d[0] for d in sorted_depts]
    totals = [d[1] for d in sorted_depts]
    colors = [deptColor(d) for d in depts]
    plotlyColors = [deptColor(d, forPlotly=True) for d in depts]

    # --- Matplotlib ---
    fig, ax = plt.subplots(figsize=(10, 6))
    bars = ax.bar(range(len(depts)), totals, color=colors)
    ax.set_xticks(range(len(depts)))
    ax.set_xticklabels(depts, rotation=45, ha="right")
    ax.set_ylabel("Expenditures ($)")
    ax.set_title("Total Expenditures by Department")
    ax.yaxis.set_major_formatter(plt.FuncFormatter(lambda x, _: formatDollars(x)))

    # Dollar labels on top of bars
    for bar, total in zip(bars, totals):
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height(),
                formatDollars(total), ha="center", va="bottom", fontsize=9)

    fig.tight_layout()

    # --- Plotly ---
    pFig = go.Figure(go.Bar(
        x=depts,
        y=totals,
        marker_color=plotlyColors,
        text=[formatDollars(t) for t in totals],
        textposition="outside",
    ))
    pFig.update_layout(
        title="Total Expenditures by Department",
        yaxis_title="Expenditures ($)",
    )

    return fig, pFig


def plotIndirectBreakdown(data):
    """Create stacked bar chart of indirect cost distribution by department.

    Returns (matplotlibFig, plotlyFig).
    """
    # Aggregate by department
    deptIndirect = {}
    for r in data:
        dept = r["department"]
        if dept not in deptIndirect:
            deptIndirect[dept] = {"campus": 0, "ovcr": 0, "coe": 0, "dept": 0}
        deptIndirect[dept]["campus"] += r["campus"]
        deptIndirect[dept]["ovcr"] += r["ovcr"]
        deptIndirect[dept]["coe"] += r["coe"]
        deptIndirect[dept]["dept"] += r["dept"]

    # Sort by total indirect descending
    sorted_depts = sorted(deptIndirect.items(),
                          key=lambda x: sum(x[1].values()), reverse=True)
    depts = [d[0] for d in sorted_depts]
    campusVals = [d[1]["campus"] for d in sorted_depts]
    ovcrVals = [d[1]["ovcr"] for d in sorted_depts]
    coeVals = [d[1]["coe"] for d in sorted_depts]
    deptVals = [d[1]["dept"] for d in sorted_depts]

    categoryColors = {
        "Campus": "#2196F3",
        "OVCR": "#FF9800",
        "COE": "#4CAF50",
        "Dept": "#9C27B0",
    }

    # --- Matplotlib ---
    fig, ax = plt.subplots(figsize=(10, 6))
    x = range(len(depts))
    bottom = [0] * len(depts)

    for label, vals in [("Campus", campusVals), ("OVCR", ovcrVals),
                        ("COE", coeVals), ("Dept", deptVals)]:
        ax.bar(x, vals, bottom=bottom, label=label, color=categoryColors[label])
        bottom = [b + v for b, v in zip(bottom, vals)]

    ax.set_xticks(x)
    ax.set_xticklabels(depts, rotation=45, ha="right")
    ax.set_ylabel("Indirect Cost ($)")
    ax.set_title("Indirect Cost Distribution by Department")
    ax.yaxis.set_major_formatter(plt.FuncFormatter(lambda x, _: formatDollars(x)))
    ax.legend()
    fig.tight_layout()

    # --- Plotly ---
    pFig = go.Figure()
    for label, vals in [("Campus", campusVals), ("OVCR", ovcrVals),
                        ("COE", coeVals), ("Dept", deptVals)]:
        pFig.add_trace(go.Bar(
            x=depts,
            y=vals,
            name=label,
            marker_color=categoryColors[label],
            text=[formatDollars(v) for v in vals],
            textposition="inside",
        ))
    pFig.update_layout(
        barmode="stack",
        title="Indirect Cost Distribution by Department",
        yaxis_title="Indirect Cost ($)",
    )

    return fig, pFig


def writeDashboard(data, outputDir):
    """Generate a self-contained dashboard.html with tabbed D3.js visualizations.

    Produces a single HTML file embedding investigator data as JSON and using
    D3.js v7 (loaded via CDN) for three interactive SVG charts:
      Tab 1: Top Investigators (horizontal bar, animated enter/update/exit)
      Tab 2: Department Totals (stacked per-investigator vertical bars)
      Tab 3: Indirect Cost Breakdown (stacked category bars)

    Controls: top-N selector, sort toggle, department filter checkboxes,
    and an optional quarter selector when per-quarter data is available.
    """
    outputDir = Path(outputDir)
    outputDir.mkdir(parents=True, exist_ok=True)

    # Serialize data and colors for embedding
    hasQuarters = len(data) > 0 and "q1" in data[0]
    hasMultiYear = len(data) > 0 and "fiscalYear" in data[0]
    dataJson = json.dumps(data)
    colorsJson = json.dumps({k: f"#{v}" for k, v in DEPT_COLORS.items()})

    # Load faculty groups (cwd first, then alongside this script)
    groupCsvPath = Path("facultyGroups.csv")
    if not groupCsvPath.exists():
        groupCsvPath = Path(__file__).parent / "facultyGroups.csv"
    facultyGroups = readFacultyGroups(groupCsvPath)
    groupsJson = json.dumps(facultyGroups)
    if facultyGroups:
        summary = ", ".join(f"{g} ({len(n)})" for g, n in facultyGroups.items())
        print(f"Faculty groups loaded from {groupCsvPath.name}: {summary}")
    else:
        print("No faculty groups found; the Group selector will be empty.")

    # Load partial appointments for FTE mode (cwd first, then alongside this script)
    apptCsvPath = Path("facultyAppointments.csv")
    if not apptCsvPath.exists():
        apptCsvPath = Path(__file__).parent / "facultyAppointments.csv"
    appointments = readFacultyAppointments(apptCsvPath)
    apptJson = json.dumps(appointments)
    if appointments:
        print(f"Partial appointments loaded: {len(appointments)} name(s) from {apptCsvPath.name}")
    else:
        print("No partial appointments found; FTE mode toggle will have no effect.")

    categoryColors = {
        "Campus": "#2196F3",
        "OVCR": "#FF9800",
        "COE": "#4CAF50",
        "Dept": "#9C27B0",
    }
    categoryColorsJson = json.dumps(categoryColors)

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Grant Expenditure Dashboard</title>
<script src="https://d3js.org/d3.v7.min.js"></script>
<style>
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{ font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
         background: #f5f7fa; color: #333; }}
  .header {{ background: #1a237e; color: #fff; padding: 20px 32px; }}
  .header h1 {{ font-size: 22px; font-weight: 600; }}
  .tab-bar {{ display: flex; background: #fff; border-bottom: 2px solid #e0e0e0;
              padding: 0 24px; }}
  .tab {{ padding: 14px 24px; cursor: pointer; font-size: 14px; font-weight: 500;
          color: #666; border-bottom: 3px solid transparent; transition: all 0.2s;
          user-select: none; }}
  .tab:hover {{ color: #1a237e; background: #f0f0ff; }}
  .tab.active {{ color: #1a237e; border-bottom-color: #1a237e; }}
  .tab-content {{ display: none; padding: 24px 32px; }}
  .tab-content.active {{ display: block; }}
  .controls {{ display: flex; gap: 20px; align-items: flex-start; flex-wrap: wrap;
               margin-bottom: 16px; padding: 16px; background: #fff;
               border-radius: 8px; box-shadow: 0 1px 3px rgba(0,0,0,0.08); }}
  .control-group {{ display: flex; flex-direction: column; gap: 4px; }}
  .control-group label {{ font-size: 12px; font-weight: 600; color: #666;
                          text-transform: uppercase; letter-spacing: 0.5px; }}
  .control-group select {{ padding: 6px 12px; border: 1px solid #ccc;
                           border-radius: 4px; font-size: 14px; }}
  .dept-filters {{ display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }}
  .dept-filters label.filter-label {{ font-size: 12px; font-weight: 600; color: #666;
                                       text-transform: uppercase; letter-spacing: 0.5px;
                                       margin-right: 4px; }}
  .dept-check {{ display: flex; align-items: center; gap: 4px; font-size: 13px;
                 cursor: pointer; }}
  .dept-check input {{ cursor: pointer; }}
  .chart-box {{ background: #fff; border-radius: 8px;
                box-shadow: 0 1px 3px rgba(0,0,0,0.08); padding: 16px;
                overflow: hidden; }}
  .chart-box svg {{ display: block; }}
  .chart-title {{ font-size: 16px; font-weight: 600; color: #333;
                  text-anchor: middle; }}
  .axis text {{ font-size: 12px; fill: #555; }}
  .axis path, .axis line {{ stroke: #ccc; }}
  .bar-label {{ font-size: 11px; fill: #333; }}
  .tooltip {{ position: fixed; pointer-events: none; background: #fff;
              border: 1px solid #ddd; border-radius: 6px; padding: 10px 14px;
              box-shadow: 0 4px 12px rgba(0,0,0,0.12); font-size: 13px;
              line-height: 1.5; opacity: 0; transition: opacity 0.15s;
              z-index: 1000; max-width: 300px; }}
  .tooltip .tt-name {{ font-weight: 600; color: #1a237e; }}
  .tooltip .tt-dept {{ color: #666; font-size: 12px; }}
  .tooltip .tt-amount {{ font-size: 15px; font-weight: 600; }}
  .legend {{ display: flex; gap: 16px; margin-top: 8px; justify-content: center; }}
  .legend-item {{ display: flex; align-items: center; gap: 5px; font-size: 13px; }}
  .legend-swatch {{ width: 14px; height: 14px; border-radius: 2px; }}
  .header-toggles {{ display: inline-flex; align-items: center; gap: 20px;
                      margin-left: auto; font-size: 13px; color: #fff; }}
  .header-toggles label {{ cursor: pointer; display: flex; align-items: center; gap: 6px; }}
  .fte-toggle {{ position: relative; width: 40px; height: 22px; }}
  .fte-toggle input {{ opacity: 0; width: 0; height: 0; }}
  .fte-toggle .slider {{
    position: absolute; inset: 0; background: rgba(255,255,255,0.3);
    border-radius: 11px; transition: 0.2s; cursor: pointer; }}
  .fte-toggle .slider::before {{
    content: ""; position: absolute; width: 16px; height: 16px;
    left: 3px; top: 3px; background: #fff; border-radius: 50%; transition: 0.2s; }}
  .fte-toggle input:checked + .slider {{ background: #4CAF50; }}
  .fte-toggle input:checked + .slider::before {{ transform: translateX(18px); }}
  .header-toggles select {{ padding: 3px 8px; border-radius: 4px; border: none;
                             font-size: 13px; }}
</style>
</head>
<body>

<div class="header" style="display:flex;align-items:center;">
  <h1>Grant Expenditure Dashboard</h1>
  <div class="header-toggles">
    <label>
      <span title="Highlight the members of one faculty group">Group</span>
      <select id="groupSelect">
        <option value="" selected>None</option>
      </select>
    </label>
    <label>
      <span title="Scale investigators with partial appointments to a 100% appointment">FTE Mode</span>
      <div class="fte-toggle">
        <input type="checkbox" id="fteModeToggle">
        <span class="slider"></span>
      </div>
    </label>
  </div>
</div>

<div class="tab-bar">
  <div class="tab active" data-tab="topInv">Top Investigators</div>
  <div class="tab" data-tab="deptTot">Department Totals</div>
  <div class="tab" data-tab="indirect">Indirect Breakdown</div>
{"" if not hasMultiYear else '''  <div class="tab" data-tab="sideBySide">Side-by-Side</div>
  <div class="tab" data-tab="combinedTotals">Combined Totals</div>
  <div class="tab" data-tab="trends">Trends</div>'''}
</div>

{"" if not hasQuarters else '''<div class="controls" style="margin: 12px 32px 0; padding: 10px 16px;">
  <div class="control-group">
    <label>Quarter</label>
    <select id="quarterSelect">
      <option value="all|all" selected>Full Year (All)</option>
    </select>
  </div>
</div>
'''}
<!-- Tab 1: Top Investigators -->
<div id="topInv" class="tab-content active">
  <div class="controls">
    <div class="control-group">
      <label>Show Top</label>
      <select id="topNSelect">
        <option value="5">5</option>
        <option value="10">10</option>
        <option value="15">15</option>
        <option value="20" selected>20</option>
        <option value="30">30</option>
        <option value="0">All</option>
      </select>
    </div>
    <div class="control-group">
      <label>Sort By</label>
      <select id="sortSelect">
        <option value="funds">By Funds</option>
        <option value="department">By Department</option>
      </select>
    </div>
    <div class="control-group">
      <label>Search Name</label>
      <input type="text" id="nameSearch" placeholder="Filter by name…"
             style="padding:6px 12px;border:1px solid #ccc;border-radius:4px;font-size:14px;min-width:180px;">
    </div>
    <div class="control-group">
      <label class="filter-label">Departments</label>
      <div class="dept-filters" id="deptFilters"></div>
    </div>
  </div>
  <div class="chart-box" id="chartTopInv"></div>
</div>

<!-- Tab 2: Department Totals -->
<div id="deptTot" class="tab-content">
  <div class="chart-box" id="chartDeptTot"></div>
</div>

<!-- Tab 3: Indirect Breakdown -->
<div id="indirect" class="tab-content">
  <div class="chart-box" id="chartIndirect"></div>
  <div class="legend" id="indirectLegend"></div>
</div>

{"" if not hasMultiYear else '''<!-- Tab 4: Side-by-Side Comparison -->
<div id="sideBySide" class="tab-content">
  <div class="controls">
    <div class="control-group">
      <label>Metric</label>
      <select id="sbsMetric">
        <option value="funds">Funds</option>
        <option value="indirect">Indirect</option>
      </select>
    </div>
    <div class="control-group">
      <label>Departments</label>
      <div class="dept-filters" id="sbsDeptFilters"></div>
    </div>
  </div>
  <div class="chart-box" id="chartSideBySide"></div>
</div>

<!-- Tab 5: Combined Totals -->
<div id="combinedTotals" class="tab-content">
  <div class="controls">
    <div class="control-group">
      <label>Show Top</label>
      <select id="ctTopN">
        <option value="5">5</option>
        <option value="10">10</option>
        <option value="15">15</option>
        <option value="20" selected>20</option>
        <option value="30">30</option>
        <option value="0">All</option>
      </select>
    </div>
    <div class="control-group">
      <label>Departments</label>
      <div class="dept-filters" id="ctDeptFilters"></div>
    </div>
  </div>
  <div class="chart-box" id="chartCombinedTotals"></div>
</div>

<!-- Tab 6: Trends -->
<div id="trends" class="tab-content">
  <div class="controls">
    <div class="control-group">
      <label>Metric</label>
      <select id="trendMetric">
        <option value="funds">Funds</option>
        <option value="indirect">Indirect</option>
      </select>
    </div>
    <div class="control-group">
      <label>Departments</label>
      <div class="dept-filters" id="trendDeptFilters"></div>
    </div>
  </div>
  <div class="chart-box" id="chartTrends"></div>
</div>
'''}
<!-- Shared tooltip -->
<div class="tooltip" id="tooltip"></div>

<script>
const DATA = {dataJson};
const DEPT_COLORS = {colorsJson};
const CAT_COLORS = {categoryColorsJson};
const CAT_KEYS = ["campus", "ovcr", "coe", "dept"];
const CAT_LABELS = {{ campus: "Campus", ovcr: "OVCR", coe: "COE", dept: "Dept" }};
const DEFAULT_COLOR = "#555555";

/* ---------- Faculty groups (highlight only) ---------- */
const FACULTY_GROUPS = {groupsJson};
const GROUP_SETS = Object.fromEntries(
  Object.entries(FACULTY_GROUPS).map(([g, names]) => [g, new Set(names)]));
const GROUP_COLOR = "#00897B";
(function populateGroupSelect() {{
  const sel = document.getElementById("groupSelect");
  Object.keys(FACULTY_GROUPS).forEach(g => {{
    const opt = document.createElement("option");
    opt.value = g; opt.textContent = g;
    sel.appendChild(opt);
  }});
}})();
function activeGroup() {{
  const el = document.getElementById("groupSelect");
  return el && el.value ? el.value : null;
}}
function isGroupMode() {{ return activeGroup() !== null; }}
function inGroup(name) {{
  const g = activeGroup();
  return g !== null && GROUP_SETS[g].has(name);
}}
function escapeHtml(t) {{
  return String(t).replace(/[&<>"']/g, c => ({{
    "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }})[c]);
}}
function groupTag(name) {{
  return inGroup(name)
    ? ' · <span style="color:' + GROUP_COLOR + ';font-weight:700">' + escapeHtml(activeGroup()) + '</span>'
    : '';
}}

function getDeptColor(dept) {{
  return DEPT_COLORS[dept] || DEFAULT_COLOR;
}}

function formatDollars(v) {{
  const abs = Math.abs(v);
  if (abs >= 1e6) return "$" + (v / 1e6).toFixed(1) + "M";
  if (abs >= 1e3) return "$" + Math.round(v / 1e3).toLocaleString() + "K";
  return "$" + Math.round(v).toLocaleString();
}}

/* ---------- Multi-Year Constants ---------- */
const FISCAL_YEARS = [...new Set(DATA.map(d => d.fiscalYear).filter(Boolean))].sort();
const IS_MULTI_YEAR = FISCAL_YEARS.length > 1;
const FY_PALETTE = ["#1976D2", "#D32F2F", "#388E3C", "#F57C00", "#7B1FA2", "#00838F"];
function getFyColor(idx) {{ return FY_PALETTE[idx % FY_PALETTE.length]; }}

/* ---------- FY projection for partial-year data ---------- */
const FY_ACTIVE_QUARTERS = {{}};
if (DATA.length > 0 && "q1" in DATA[0] && "fiscalYear" in DATA[0]) {{
  const fyQtotals = {{}};
  DATA.forEach(d => {{
    const fy = d.fiscalYear;
    if (!fyQtotals[fy]) fyQtotals[fy] = {{ q1: 0, q2: 0, q3: 0, q4: 0 }};
    fyQtotals[fy].q1 += Math.abs(d.q1 || 0);
    fyQtotals[fy].q2 += Math.abs(d.q2 || 0);
    fyQtotals[fy].q3 += Math.abs(d.q3 || 0);
    fyQtotals[fy].q4 += Math.abs(d.q4 || 0);
  }});
  Object.entries(fyQtotals).forEach(([fy, qt]) => {{
    const active = ["q1","q2","q3","q4"].filter(q => qt[q] > 0);
    FY_ACTIVE_QUARTERS[fy] = {{ count: active.length, quarters: active }};
  }});
}}
function getFyProjectionFactor(fy) {{
  const info = FY_ACTIVE_QUARTERS[fy];
  if (!info || info.count === 0 || info.count === 4) return 1;
  return 4 / info.count;
}}
function getFyActiveLabel(fy) {{
  const info = FY_ACTIVE_QUARTERS[fy];
  if (!info || info.count === 4) return "";
  return info.quarters.map(q => q.toUpperCase()).join("+") + " actual";
}}

/* ---------- FTE Mode ---------- */
/* Scales each investigator with a partial appointment up to a 100%
   appointment: values are multiplied by 100 / appointment percent. */
const APPOINTMENTS = {apptJson};
function isFteMode() {{
  const el = document.getElementById("fteModeToggle");
  return el ? el.checked : false;
}}
function applyFteMode(rows) {{
  if (!isFteMode()) return rows;
  return rows.map(d => {{
    const pct = APPOINTMENTS[d.name];
    if (!pct || pct >= 100) return d;
    const k = 100 / pct;
    return {{
      ...d,
      funds: d.funds * k,
      indirect: d.indirect * k,
      campus: d.campus * k,
      ovcr: d.ovcr * k,
      coe: d.coe * k,
      dept: d.dept * k,
      ...("q1" in d ? {{ q1: d.q1 * k, q2: d.q2 * k, q3: d.q3 * k, q4: d.q4 * k }} : {{}})
    }};
  }});
}}
document.getElementById("fteModeToggle").addEventListener("change", () => {{
  if (topInvState.svg) {{ topInvState.svg.remove(); topInvState.svg = null; }}
  renderTopInvestigators();
  renderDeptTotals();
  renderIndirectBreakdown();
  if (IS_MULTI_YEAR) {{ renderSideBySide(); renderCombinedTotals(); renderTrends(); }}
}});
document.getElementById("groupSelect").addEventListener("change", () => {{
  if (topInvState.svg) {{ topInvState.svg.remove(); topInvState.svg = null; }}
  renderTopInvestigators();
  renderDeptTotals();
  if (IS_MULTI_YEAR) {{ renderCombinedTotals(); }}
}});

/* ---------- Quarter-aware data ---------- */
const HAS_QUARTERS = DATA.length > 0 && "q1" in DATA[0];
const Q_LABELS = {{ q1: "Q1 (Jul\u2013Sep)", q2: "Q2 (Oct\u2013Dec)", q3: "Q3 (Jan\u2013Mar)", q4: "Q4 (Apr\u2013Jun)" }};

// Populate quarter selector dynamically
(function() {{
  const sel = document.getElementById("quarterSelect");
  if (!sel || !HAS_QUARTERS) return;
  if (IS_MULTI_YEAR) {{
    // Per-FY options
    FISCAL_YEARS.forEach(fy => {{
      const activeQs = FY_ACTIVE_QUARTERS[fy];
      const qs = activeQs ? activeQs.quarters : ["q1","q2","q3","q4"];
      const opt = document.createElement("option");
      opt.value = "all|" + fy;
      opt.textContent = fy + " Full Year";
      sel.appendChild(opt);
      qs.forEach(q => {{
        const opt2 = document.createElement("option");
        opt2.value = q + "|" + fy;
        opt2.textContent = fy + " " + Q_LABELS[q];
        sel.appendChild(opt2);
      }});
    }});
  }} else {{
    // Single-FY: simple quarter options
    ["q1","q2","q3","q4"].forEach(q => {{
      const opt = document.createElement("option");
      opt.value = q + "|all";
      opt.textContent = Q_LABELS[q];
      sel.appendChild(opt);
    }});
  }}
}})();

function getSelectedQuarter() {{
  const el = document.getElementById("quarterSelect");
  if (!el) return {{ q: "all", fy: "all" }};
  const [q, fy] = el.value.split("|");
  return {{ q, fy }};
}}
function getFunds(d) {{
  const {{ q, fy }} = getSelectedQuarter();
  if (fy !== "all" && d.fiscalYear && d.fiscalYear !== fy) return 0;
  if (q === "all") return d.funds;
  return d[q] || 0;
}}
// Build a quarter-filtered view of DATA with recalculated indirect splits
function getActiveData() {{
  const {{ q, fy }} = getSelectedQuarter();
  let rows = DATA;
  // Filter by FY if specific FY selected
  if (fy !== "all") {{
    rows = rows.filter(d => !d.fiscalYear || d.fiscalYear === fy);
  }}
  // Filter by quarter if specific quarter selected
  if (q !== "all") {{
    rows = rows.map(d => {{
      const f = d[q] || 0;
      const ratio = d.funds !== 0 ? f / d.funds : 0;
      return {{
        ...d,
        funds: f,
        indirect: d.indirect * ratio,
        campus: d.campus * ratio,
        ovcr: d.ovcr * ratio,
        coe: d.coe * ratio,
        dept: d.dept * ratio,
      }};
    }});
  }}
  return applyFteMode(rows);
}}

/* ---------- Tooltip helpers ---------- */
const tooltip = d3.select("#tooltip");
function showTooltip(evt, html) {{
  tooltip.html(html).style("opacity", 1);
  positionTooltip(evt);
}}
function positionTooltip(evt) {{
  const tt = document.getElementById("tooltip");
  const ttRect = tt.getBoundingClientRect();
  let x = evt.clientX + 14;
  let y = evt.clientY - 10;
  if (x + ttRect.width > window.innerWidth - 8) x = evt.clientX - ttRect.width - 14;
  if (y + ttRect.height > window.innerHeight - 8) y = window.innerHeight - ttRect.height - 8;
  if (y < 8) y = 8;
  tooltip.style("left", x + "px").style("top", y + "px");
}}
function hideTooltip() {{
  tooltip.style("opacity", 0);
}}

/* ---------- Tab switching ---------- */
document.querySelectorAll(".tab").forEach(tab => {{
  tab.addEventListener("click", () => {{
    document.querySelectorAll(".tab").forEach(t => t.classList.remove("active"));
    document.querySelectorAll(".tab-content").forEach(tc => tc.classList.remove("active"));
    tab.classList.add("active");
    document.getElementById(tab.dataset.tab).classList.add("active");
    scheduleResize();
  }});
}});

/* ---------- Department filter checkboxes ---------- */
const allDepts = [...new Set(DATA.map(d => d.department))].sort();
const filtersDiv = document.getElementById("deptFilters");
allDepts.forEach(dept => {{
  const lbl = document.createElement("label");
  lbl.className = "dept-check";
  const cb = document.createElement("input");
  cb.type = "checkbox";
  cb.checked = true;
  cb.value = dept;
  cb.addEventListener("change", renderTopInvestigators);
  lbl.appendChild(cb);
  lbl.appendChild(document.createTextNode(dept));
  filtersDiv.appendChild(lbl);
}});

/* ---------- Resize handling ---------- */
let resizeTimer;
function scheduleResize() {{
  clearTimeout(resizeTimer);
  resizeTimer = setTimeout(() => {{
    // Reset persistent SVG on resize so it adapts to new container width
    if (topInvState.svg) {{ topInvState.svg.remove(); topInvState.svg = null; }}
    renderTopInvestigators(true);
    renderDeptTotals();
    renderIndirectBreakdown();
    if (IS_MULTI_YEAR) {{ renderSideBySide(); renderCombinedTotals(); renderTrends(); }}
  }}, 120);
}}
new ResizeObserver(scheduleResize).observe(document.body);

/* ---------- Tab 1: Top Investigators (horizontal bar chart) ---------- */
// Persistent SVG: created once, updated via enter/update/exit
let topInvState = {{ svg: null, g: null, xAxisG: null, titleEl: null }};

function renderTopInvestigators(instant) {{
  const container = document.getElementById("chartTopInv");
  const topN = parseInt(document.getElementById("topNSelect").value);
  const sortBy = document.getElementById("sortSelect").value;
  const dur = (instant === true) ? 0 : 800;

  const activeDepts = new Set();
  filtersDiv.querySelectorAll("input:checked").forEach(cb => activeDepts.add(cb.value));

  const searchTerm = (document.getElementById("nameSearch").value || "").trim().toLowerCase();
  // Filter out $0-funds rows; they add vertical clutter without conveying
  // information. Sub-$1 magnitudes are treated as zero to ignore rounding noise.
  let filtered = getActiveData()
    .filter(d => activeDepts.has(d.department))
    .filter(d => Math.abs(d.funds) >= 1);

  if (searchTerm) {{
    // Name search: show all matches regardless of topN
    filtered = filtered.filter(d => d.name.toLowerCase().includes(searchTerm));
    filtered.sort((a, b) => b.funds - a.funds);
  }} else {{
    // Normal top-N by funds
    filtered.sort((a, b) => b.funds - a.funds);
    if (topN > 0) filtered = filtered.slice(0, topN);
  }}

  // Then re-sort for display
  if (sortBy === "department") {{
    filtered.sort((a, b) => {{
      if (a.department < b.department) return -1;
      if (a.department > b.department) return 1;
      return b.funds - a.funds;
    }});
  }}

  // Unique key per row; include fiscalYear so multi-year datasets don't
  // collapse two FY rows for the same person into one y-band (which would
  // cause overlapping bars and stranded labels on the same row).
  const key = d => d.name + "|" + d.department + "|" + (d.fiscalYear || "");
  const displayLabel = d => d.fiscalYear
      ? `${{d.name}} (${{d.department}}, ${{d.fiscalYear}})`
      : `${{d.name}} (${{d.department}})`;

  const count = filtered.length;
  const margin = {{ top: 40, right: 100, bottom: 40, left: 220 }};
  const width = Math.max(200, container.clientWidth - margin.left - margin.right);
  const barHeight = 26;
  const barPad = 4;
  const height = Math.max(300, count * (barHeight + barPad));
  const fullW = width + margin.left + margin.right;
  const fullH = height + margin.top + margin.bottom;

  const maxFunds = d3.max(filtered, d => d.funds) || 1;

  const x = d3.scaleLinear()
    .domain([0, maxFunds * 1.12])
    .range([0, width]);

  const y = d3.scaleBand()
    .domain(filtered.map(key))
    .range([0, height])
    .padding(0.15);

  // Create persistent SVG on first call
  if (!topInvState.svg) {{
    topInvState.svg = d3.select(container).append("svg");
    topInvState.g = topInvState.svg.append("g")
      .attr("transform", `translate(${{margin.left}},${{margin.top}})`);
    topInvState.xAxisG = topInvState.g.append("g").attr("class", "axis");
    topInvState.titleEl = topInvState.svg.append("text").attr("class", "chart-title");
  }}

  const svg = topInvState.svg;
  const g = topInvState.g;

  svg.transition().duration(dur)
    .attr("width", fullW)
    .attr("height", fullH);

  // Title
  topInvState.titleEl
    .attr("x", fullW / 2).attr("y", 26)
    .text("Top " + count + " Investigators by Expenditures");

  // X axis
  topInvState.xAxisG
    .attr("transform", `translate(0,${{height}})`)
    .transition().duration(dur)
    .call(d3.axisBottom(x).ticks(6).tickFormat(formatDollars));

  // --- BARS: enter / update / exit ---
  const bars = g.selectAll(".bar")
    .data(filtered, key);

  // EXIT: slide right and fade out, then remove
  bars.exit()
    .transition().duration(dur * 0.6).ease(d3.easeCubicIn)
    .attr("x", width + 20)
    .style("opacity", 0)
    .remove();

  // ENTER: new bars start at width 0
  const barsEnter = bars.enter().append("rect")
    .attr("class", "bar")
    .attr("x", 0)
    .attr("width", 0)
    .attr("height", y.bandwidth())
    .attr("y", d => y(key(d)))
    .attr("fill", d => getDeptColor(d.department))
    .attr("stroke", "none")
    .attr("stroke-width", 0)
    .attr("rx", 3)
    .style("opacity", 0)
    .on("mouseover", function(evt, d) {{
      d3.select(this).style("opacity", 0.8);
      showTooltip(evt,
        `<div class="tt-name">${{d.name}}</div>` +
        `<div class="tt-dept">${{d.department}}${{groupTag(d.name)}}</div>` +
        `<div class="tt-amount">${{formatDollars(d.funds)}}</div>`);
    }})
    .on("mousemove", positionTooltip)
    .on("mouseout", function() {{
      d3.select(this).style("opacity", 1);
      hideTooltip();
    }});

  // ENTER + UPDATE: slide to new position and width.
  // Negative-funds rows render no bar (zero width); their red name + amount
  // labels signal the correction without a misleading reversed bar.
  barsEnter.merge(bars)
    .transition().duration(dur).delay((d, i) => i * 15).ease(d3.easeCubicOut)
    .attr("y", d => y(key(d)))
    .attr("height", y.bandwidth())
    .attr("width", d => d.funds > 0 ? x(d.funds) : 0)
    .attr("stroke", d => inGroup(d.name) ? GROUP_COLOR : "none")
    .attr("stroke-width", d => inGroup(d.name) ? 2.5 : 0)
    .style("opacity", d => d.funds > 0 ? 1 : 0);

  // --- LABELS: enter / update / exit ---
  const labels = g.selectAll(".y-label")
    .data(filtered, key);

  labels.exit()
    .transition().duration(dur * 0.5)
    .style("opacity", 0)
    .remove();

  const labelsEnter = labels.enter().append("text")
    .attr("class", "y-label")
    .attr("x", -8)
    .attr("dy", "0.35em")
    .attr("text-anchor", "end")
    .style("font-size", "11px")
    .style("fill", "#555")
    .style("opacity", 0);

  const allLabels = labelsEnter.merge(labels);
  allLabels.each(function(d) {{
    const el = d3.select(this);
    el.selectAll("tspan").remove();
    if (inGroup(d.name)) {{
      el.append("tspan").attr("fill", GROUP_COLOR).attr("font-weight", "700").text("\u25c6 ");
    }}
    el.append("tspan").text(displayLabel(d));
  }});
  allLabels
    .transition().duration(dur).delay((d, i) => i * 15).ease(d3.easeCubicOut)
    .attr("y", d => y(key(d)) + y.bandwidth() / 2)
    .style("fill", d => d.funds < 0 ? "#d32f2f"
                       : (inGroup(d.name) ? GROUP_COLOR : "#555"))
    .style("font-weight", d => (d.funds < 0 || inGroup(d.name)) ? "600" : "400")
    .style("opacity", 1);

  // --- DOLLAR LABELS: enter / update / exit ---
  const dlabels = g.selectAll(".bar-label")
    .data(filtered, key);

  dlabels.exit()
    .transition().duration(dur * 0.5)
    .style("opacity", 0)
    .remove();

  const dlabelsEnter = dlabels.enter().append("text")
    .attr("class", "bar-label")
    .attr("dy", "0.35em")
    .style("opacity", 0);

  dlabelsEnter.merge(dlabels)
    .text(d => formatDollars(d.funds))
    .transition().duration(dur).delay((d, i) => i * 15).ease(d3.easeCubicOut)
    // Negative funds: anchor label at bar origin (x(d.funds)+6 would be off-canvas).
    .attr("x", d => d.funds < 0 ? 4 : x(d.funds) + 6)
    .attr("y", d => y(key(d)) + y.bandwidth() / 2)
    .style("fill", d => d.funds < 0 ? "#d32f2f" : "#333")
    .style("font-weight", d => d.funds < 0 ? "600" : "400")
    .style("opacity", 1);
}}

document.getElementById("topNSelect").addEventListener("change", renderTopInvestigators);
document.getElementById("sortSelect").addEventListener("change", renderTopInvestigators);
document.getElementById("nameSearch").addEventListener("input", () => {{
  if (topInvState.svg) {{ topInvState.svg.remove(); topInvState.svg = null; }}
  renderTopInvestigators();
}});

/* ---------- Tab 2: Department Totals (stacked individuals) ---------- */
function lightenColor(hex, amount) {{
  // Blend hex color toward white by amount (0 = original, 1 = white)
  const r = parseInt(hex.slice(1,3), 16);
  const g = parseInt(hex.slice(3,5), 16);
  const b = parseInt(hex.slice(5,7), 16);
  const lr = Math.round(r + (255 - r) * amount);
  const lg = Math.round(g + (255 - g) * amount);
  const lb = Math.round(b + (255 - b) * amount);
  return `rgb(${{lr}},${{lg}},${{lb}})`;
}}

function complementaryColor(hex) {{
  // True complementary: rotate HSL hue by 180°, keep saturation/luminance.
  // Produces a high-contrast pop against the original dept color.
  const r = parseInt(hex.slice(1,3), 16) / 255;
  const g = parseInt(hex.slice(3,5), 16) / 255;
  const b = parseInt(hex.slice(5,7), 16) / 255;
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  let h, s, l = (max + min) / 2;
  if (max === min) {{ h = 0; s = 0; }}
  else {{
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    if (max === r) h = ((g - b) / d + (g < b ? 6 : 0)) / 6;
    else if (max === g) h = ((b - r) / d + 2) / 6;
    else h = ((r - g) / d + 4) / 6;
  }}
  h = (h + 0.5) % 1;                  // rotate 180°
  s = Math.min(1, Math.max(s, 0.7));  // ensure vivid
  l = Math.min(0.6, Math.max(l, 0.45)); // mid-range so it's neither too dark nor too pale
  const hue2rgb = (p, q, t) => {{
    if (t < 0) t += 1; if (t > 1) t -= 1;
    if (t < 1/6) return p + (q - p) * 6 * t;
    if (t < 1/2) return q;
    if (t < 2/3) return p + (q - p) * (2/3 - t) * 6;
    return p;
  }};
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const nr = Math.round(hue2rgb(p, q, h + 1/3) * 255);
  const ng = Math.round(hue2rgb(p, q, h) * 255);
  const nb = Math.round(hue2rgb(p, q, h - 1/3) * 255);
  return `rgb(${{nr}},${{ng}},${{nb}})`;
}}

function renderDeptTotals() {{
  const container = document.getElementById("chartDeptTot");

  // Group investigators by department
  const activeData = getActiveData();
  const grouped = {{}};
  activeData.forEach(d => {{
    if (!grouped[d.department]) grouped[d.department] = [];
    grouped[d.department].push(d);
  }});

  // Sort departments by net total descending
  const deptTotals = Object.entries(grouped).map(([dept, inv]) => ({{
    dept, investigators: inv, total: inv.reduce((s, d) => s + d.funds, 0)
  }}));
  deptTotals.sort((a, b) => b.total - a.total);

  // Build stacked segments; positives stack up, negatives stack down from peak
  const segments = [];
  let globalPeak = 0;
  deptTotals.forEach(dt => {{
    // With a group selected, stack its members at the bottom (anchored at $0)
    // so the group's contribution to each dept is directly readable from the
    // y-axis. Within members and non-members, sort by funds.
    const sortFn = (a, b) => {{
      if (isGroupMode()) {{
        const aE = inGroup(a.name), bE = inGroup(b.name);
        if (aE && !bE) return -1;
        if (!aE && bE) return 1;
      }}
      return b.funds - a.funds;
    }};
    const sortFnNeg = (a, b) => {{
      if (isGroupMode()) {{
        const aE = inGroup(a.name), bE = inGroup(b.name);
        if (aE && !bE) return -1;
        if (!aE && bE) return 1;
      }}
      return a.funds - b.funds;
    }};
    const positives = dt.investigators.filter(d => d.funds > 0).sort(sortFn);
    const negatives = dt.investigators.filter(d => d.funds < 0).sort(sortFnNeg);
    const posCount = positives.length;
    const negCount = negatives.length;

    // Group members fill with the dept's complementary color (HSL hue + 180°)
    // so they're maximally distinguishable from the surrounding gradient.
    const groupColor = complementaryColor(getDeptColor(dt.dept));

    // Stack positives from 0 upward
    let cum = 0;
    positives.forEach((inv, i) => {{
      const y0 = cum;
      const y1 = cum + inv.funds;
      const lightness = posCount > 1 ? (i / (posCount - 1)) * 0.55 : 0;
      const fillColor = inGroup(inv.name)
        ? groupColor
        : lightenColor(getDeptColor(dt.dept), lightness);
      segments.push({{
        dept: dt.dept, name: inv.name, funds: inv.funds,
        y0, y1, rank: i + 1, total: dt.investigators.length,
        color: fillColor,
        deptTotal: dt.total, isNeg: false
      }});
      cum = y1;
    }});
    dt.grossPositive = cum;
    if (cum > globalPeak) globalPeak = cum;

    // Stack negatives downward from grossPositive
    negatives.forEach((inv, i) => {{
      const y0 = cum;
      const y1 = cum + inv.funds; // funds < 0, so y1 < y0
      const lightness = negCount > 1 ? (i / (negCount - 1)) * 0.35 : 0;
      // Group-member negatives use the same complementary fill; sign is conveyed by
      // the tooltip "(correction)" label, not color.
      const fillColor = inGroup(inv.name)
        ? groupColor
        : lightenColor("#ef5350", lightness);
      segments.push({{
        dept: dt.dept, name: inv.name, funds: inv.funds,
        y0: y1, y1: y0, // swap so y0 < y1 (bottom < top) for rendering
        rank: posCount + i + 1, total: dt.investigators.length,
        color: fillColor,
        deptTotal: dt.total, isNeg: true
      }});
      cum = y1;
    }});
  }});

  const depts = deptTotals.map(d => d.dept);
  const maxVal = Math.max(d3.max(deptTotals, d => d.total), globalPeak) || 1;

  const margin = {{ top: 50, right: 20, bottom: 120, left: 80 }};
  const width = container.clientWidth - margin.left - margin.right;
  const height = 400;

  d3.select(container).select("svg").remove();

  const svg = d3.select(container).append("svg")
    .attr("width", width + margin.left + margin.right)
    .attr("height", height + margin.top + margin.bottom);

  const g = svg.append("g")
    .attr("transform", `translate(${{margin.left}},${{margin.top}})`);

  svg.append("text")
    .attr("class", "chart-title")
    .attr("x", (width + margin.left + margin.right) / 2)
    .attr("y", 24)
    .text("Total Expenditures by Department");

  const x = d3.scaleBand()
    .domain(depts)
    .range([0, width])
    .padding(0.25);

  const y = d3.scaleLinear()
    .domain([0, maxVal * 1.18])
    .range([height, 0]);

  // X axis
  g.append("g")
    .attr("class", "axis")
    .attr("transform", `translate(0,${{height}})`)
    .call(d3.axisBottom(x))
    .selectAll("text")
    .attr("transform", "rotate(-40)")
    .style("text-anchor", "end");

  // Y axis
  g.append("g")
    .attr("class", "axis")
    .call(d3.axisLeft(y).ticks(6).tickFormat(formatDollars));

  // Y axis label
  g.append("text")
    .attr("class", "axis")
    .attr("transform", "rotate(-90)")
    .attr("y", -65)
    .attr("x", -height / 2)
    .attr("text-anchor", "middle")
    .style("font-size", "13px")
    .text("Expenditures ($)");

  // Stats below x-axis labels
  const statsY = height + 62;
  const statLines = [
    {{ label: "PIs", fn: d => d.investigators.length }},
    {{ label: "Avg", fn: d => formatDollars(d.total / d.investigators.length) }},
    {{ label: "Med", fn: d => {{
      const sorted = d.investigators.map(i => i.funds).sort((a, b) => a - b);
      const mid = Math.floor(sorted.length / 2);
      return formatDollars(sorted.length % 2 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2);
    }} }},
  ];
  statLines.forEach((stat, si) => {{
    // Row label on the left
    g.append("text")
      .attr("x", -8)
      .attr("y", statsY + si * 16)
      .attr("text-anchor", "end")
      .style("font-size", "11px")
      .style("font-weight", "600")
      .style("fill", "#888")
      .text(stat.label);
    // Value per department
    g.selectAll(".stat-" + si)
      .data(deptTotals)
      .enter().append("text")
      .attr("class", "stat-" + si)
      .attr("x", d => x(d.dept) + x.bandwidth() / 2)
      .attr("y", statsY + si * 16)
      .attr("text-anchor", "middle")
      .style("font-size", "11px")
      .style("fill", "#555")
      .text(d => stat.fn(d));
  }});

  // Stacked investigator segments
  g.selectAll(".seg")
    .data(segments)
    .enter().append("rect")
    .attr("class", "seg")
    .attr("x", d => x(d.dept))
    .attr("width", x.bandwidth())
    .attr("y", height)
    .attr("height", 0)
    .attr("fill", d => d.color)
    .attr("stroke", d => inGroup(d.name) ? "#222" : "#fff")
    .attr("stroke-width", d => inGroup(d.name) ? 1.5 : 0.5)
    .on("mouseover", function(evt, d) {{
      const groupStroke = inGroup(d.name) ? "#222" : "#333";
      d3.select(this).style("opacity", 0.8).attr("stroke", groupStroke).attr("stroke-width", inGroup(d.name) ? 2.5 : 1.5);
      const negLabel = d.isNeg ? ' <span style="color:#ef5350">(correction)</span>' : '';
      const groupLabel = groupTag(d.name);
      showTooltip(evt,
        `<div class="tt-name">${{d.name}}${{negLabel}}</div>` +
        `<div class="tt-dept">${{d.dept}} \u2014 #${{d.rank}} of ${{d.total}}${{groupLabel}}</div>` +
        `<div class="tt-amount">${{formatDollars(d.funds)}}</div>` +
        `<div style="font-size:12px;color:#888;margin-top:4px;border-top:1px solid #eee;padding-top:4px">Dept net total: ${{formatDollars(d.deptTotal)}}</div>`);
    }})
    .on("mousemove", positionTooltip)
    .on("mouseout", function(evt, d) {{
      d3.select(this).style("opacity", 1)
        .attr("stroke", inGroup(d.name) ? "#222" : "#fff")
        .attr("stroke-width", inGroup(d.name) ? 1.5 : 0.5);
      hideTooltip();
    }})
    .transition().duration(500).ease(d3.easeCubicOut)
    .attr("y", d => y(d.y1))
    .attr("height", d => y(d.y0) - y(d.y1));

  // For departments with corrections: horizontal line at net total
  deptTotals.filter(d => d.grossPositive !== d.total).forEach(d => {{
    g.append("line")
      .attr("x1", x(d.dept) - 4)
      .attr("x2", x(d.dept) + x.bandwidth() + 4)
      .attr("y1", y(d.total))
      .attr("y2", y(d.total))
      .attr("stroke", "#333")
      .attr("stroke-width", 2)
      .attr("stroke-dasharray", "6,3");
  }});

  // Dollar labels directly above each bar with white outline for readability
  // For depts with corrections, label goes above the gross positive peak
  function labelTop(d) {{
    return d.grossPositive > d.total ? y(d.grossPositive) - 8 : y(d.total) - 8;
  }}

  g.selectAll(".bar-label-bg")
    .data(deptTotals)
    .enter().append("text")
    .attr("class", "bar-label-bg")
    .attr("x", d => x(d.dept) + x.bandwidth() / 2)
    .attr("y", labelTop)
    .attr("text-anchor", "middle")
    .text(d => formatDollars(d.total) + (d.grossPositive > d.total ? " net" : ""))
    .style("font-size", "11px")
    .style("font-weight", "600")
    .style("stroke", "#fff")
    .style("stroke-width", 4)
    .style("stroke-linejoin", "round")
    .style("paint-order", "stroke")
    .style("opacity", 0)
    .transition().delay(300).duration(300)
    .style("opacity", 1);

  g.selectAll(".bar-label")
    .data(deptTotals)
    .enter().append("text")
    .attr("class", "bar-label")
    .attr("x", d => x(d.dept) + x.bandwidth() / 2)
    .attr("y", labelTop)
    .attr("text-anchor", "middle")
    .text(d => formatDollars(d.total) + (d.grossPositive > d.total ? " net" : ""))
    .style("font-size", "11px")
    .style("font-weight", "600")
    .style("opacity", 0)
    .transition().delay(300).duration(300)
    .style("opacity", 1);
}}

/* ---------- Tab 3: Indirect Breakdown (stacked bar chart) ---------- */
function renderIndirectBreakdown() {{
  const container = document.getElementById("chartIndirect");
  const activeData = getActiveData();
  const agg = {{}};
  activeData.forEach(d => {{
    if (!agg[d.department]) agg[d.department] = {{ campus: 0, ovcr: 0, coe: 0, dept: 0 }};
    agg[d.department].campus += d.campus;
    agg[d.department].ovcr += d.ovcr;
    agg[d.department].coe += d.coe;
    agg[d.department].dept += d.dept;
  }});

  const sorted = Object.entries(agg).sort(
    (a, b) => (b[1].campus + b[1].ovcr + b[1].coe + b[1].dept)
            - (a[1].campus + a[1].ovcr + a[1].coe + a[1].dept)
  );

  // Build stack-friendly data
  const stackData = sorted.map(([dept, v]) => ({{
    department: dept, campus: v.campus, ovcr: v.ovcr, coe: v.coe, dept: v.dept
  }}));

  const depts = stackData.map(d => d.department);

  const stack = d3.stack().keys(CAT_KEYS);
  const series = stack(stackData);

  const margin = {{ top: 40, right: 20, bottom: 70, left: 80 }};
  const width = container.clientWidth - margin.left - margin.right;
  const height = 400;

  d3.select(container).select("svg").remove();

  const svg = d3.select(container).append("svg")
    .attr("width", width + margin.left + margin.right)
    .attr("height", height + margin.top + margin.bottom);

  const g = svg.append("g")
    .attr("transform", `translate(${{margin.left}},${{margin.top}})`);

  svg.append("text")
    .attr("class", "chart-title")
    .attr("x", (width + margin.left + margin.right) / 2)
    .attr("y", 26)
    .text("Indirect Cost Distribution by Department");

  const maxTotal = d3.max(stackData, d => d.campus + d.ovcr + d.coe + d.dept) || 1;

  const x = d3.scaleBand()
    .domain(depts)
    .range([0, width])
    .padding(0.25);

  const y = d3.scaleLinear()
    .domain([0, maxTotal * 1.1])
    .range([height, 0]);

  // X axis
  g.append("g")
    .attr("class", "axis")
    .attr("transform", `translate(0,${{height}})`)
    .call(d3.axisBottom(x))
    .selectAll("text")
    .attr("transform", "rotate(-40)")
    .style("text-anchor", "end");

  // Y axis
  g.append("g")
    .attr("class", "axis")
    .call(d3.axisLeft(y).ticks(6).tickFormat(formatDollars));

  // Y axis label
  g.append("text")
    .attr("class", "axis")
    .attr("transform", "rotate(-90)")
    .attr("y", -65)
    .attr("x", -height / 2)
    .attr("text-anchor", "middle")
    .style("font-size", "13px")
    .text("Indirect Cost ($)");

  // Stacked bars
  g.selectAll(".layer")
    .data(series)
    .enter().append("g")
    .attr("class", "layer")
    .attr("fill", d => CAT_COLORS[CAT_LABELS[d.key]])
    .selectAll("rect")
    .data(d => d.map(seg => ({{ ...seg, key: d.key }})))
    .enter().append("rect")
    .attr("x", d => x(d.data.department))
    .attr("width", x.bandwidth())
    .attr("y", height)
    .attr("height", 0)
    .attr("rx", 1)
    .on("mouseover", function(evt, d) {{
      d3.select(this).style("opacity", 0.8);
      const dept = d.data.department;
      const cat = CAT_LABELS[d.key];
      const val = d[1] - d[0];
      const total = d.data.campus + d.data.ovcr + d.data.coe + d.data.dept;
      showTooltip(evt,
        `<div class="tt-name">${{dept}}</div>` +
        `<div class="tt-dept" style="margin-bottom:4px">${{cat}}: ${{formatDollars(val)}}</div>` +
        `<div style="font-size:12px;color:#888">` +
        CAT_KEYS.map(k =>
          `<span style="color:${{CAT_COLORS[CAT_LABELS[k]]}}">\u25A0</span> ${{CAT_LABELS[k]}}: ${{formatDollars(d.data[k])}}`
        ).join("<br>") +
        `</div>` +
        `<div class="tt-amount" style="margin-top:4px;border-top:1px solid #eee;padding-top:4px">Total: ${{formatDollars(total)}}</div>`);
    }})
    .on("mousemove", positionTooltip)
    .on("mouseout", function() {{
      d3.select(this).style("opacity", 1);
      hideTooltip();
    }})
    .transition().duration(500).ease(d3.easeCubicOut)
    .attr("y", d => y(d[1]))
    .attr("height", d => y(d[0]) - y(d[1]));

  // Legend
  const legendDiv = document.getElementById("indirectLegend");
  legendDiv.innerHTML = "";
  CAT_KEYS.forEach(k => {{
    const item = document.createElement("div");
    item.className = "legend-item";
    const swatch = document.createElement("div");
    swatch.className = "legend-swatch";
    swatch.style.background = CAT_COLORS[CAT_LABELS[k]];
    item.appendChild(swatch);
    item.appendChild(document.createTextNode(CAT_LABELS[k]));
    legendDiv.appendChild(item);
  }});
}}

/* ---------- Multi-Year Tabs ---------- */
if (IS_MULTI_YEAR) {{
  // Build department filter checkboxes for new tabs
  ["sbsDeptFilters", "ctDeptFilters", "trendDeptFilters"].forEach(id => {{
    const div = document.getElementById(id);
    if (!div) return;
    allDepts.forEach(dept => {{
      const lbl = document.createElement("label");
      lbl.className = "dept-check";
      const cb = document.createElement("input");
      cb.type = "checkbox"; cb.checked = true; cb.value = dept;
      cb.addEventListener("change", () => {{
        if (id === "sbsDeptFilters") renderSideBySide();
        else if (id === "ctDeptFilters") renderCombinedTotals();
        else renderTrends();
      }});
      lbl.appendChild(cb);
      lbl.appendChild(document.createTextNode(dept));
      div.appendChild(lbl);
    }});
  }});

  document.getElementById("sbsMetric").addEventListener("change", renderSideBySide);
  document.getElementById("ctTopN").addEventListener("change", renderCombinedTotals);
  document.getElementById("trendMetric").addEventListener("change", renderTrends);
}}

/* ---------- Tab 4: Side-by-Side Comparison ---------- */
function renderSideBySide() {{
  const container = document.getElementById("chartSideBySide");
  if (!container) return;
  const metric = document.getElementById("sbsMetric").value;
  const activeDepts = new Set();
  document.querySelectorAll("#sbsDeptFilters input:checked").forEach(cb => activeDepts.add(cb.value));

  // Aggregate actual per (dept, fy); apply FTE Mode
  const activeData = applyFteMode(DATA);
  const agg = {{}};
  activeData.forEach(d => {{
    if (!activeDepts.has(d.department)) return;
    const key = d.department + "|" + d.fiscalYear;
    agg[key] = (agg[key] || 0) + d[metric];
  }});

  // Build grouped data with actual + projected
  const deptMap = {{}};
  Object.entries(agg).forEach(([key, val]) => {{
    const [dept, fy] = key.split("|");
    if (!deptMap[dept]) deptMap[dept] = {{}};
    deptMap[dept][fy] = val;
  }});
  const grouped = Object.entries(deptMap).map(([dept, fyVals]) => ({{
    dept,
    values: FISCAL_YEARS.map(fy => {{
      const actual = fyVals[fy] || 0;
      const factor = getFyProjectionFactor(fy);
      const projected = actual * factor;
      return {{ fy, actual, projected, isPartial: factor > 1 }};
    }}),
    total: FISCAL_YEARS.reduce((s, fy) => s + (fyVals[fy] || 0), 0)
  }}));
  grouped.sort((a, b) => b.total - a.total);

  const margin = {{ top: 50, right: 20, bottom: 120, left: 80 }};
  const width = Math.max(400, container.clientWidth - margin.left - margin.right);
  const height = 400;

  d3.select(container).select("svg").remove();
  const svg = d3.select(container).append("svg")
    .attr("width", width + margin.left + margin.right)
    .attr("height", height + margin.top + margin.bottom);

  // Define stripe pattern for projected portions
  const defs = svg.append("defs");
  FISCAL_YEARS.forEach((fy, i) => {{
    const col = getFyColor(i);
    const pat = defs.append("pattern")
      .attr("id", "stripe-" + i)
      .attr("width", 6).attr("height", 6)
      .attr("patternUnits", "userSpaceOnUse")
      .attr("patternTransform", "rotate(45)");
    pat.append("rect").attr("width", 6).attr("height", 6).attr("fill", col).attr("opacity", 0.25);
    pat.append("line").attr("x1", 0).attr("y1", 0).attr("x2", 0).attr("y2", 6)
      .attr("stroke", col).attr("stroke-width", 2).attr("opacity", 0.6);
  }});

  const g = svg.append("g").attr("transform", `translate(${{margin.left}},${{margin.top}})`);

  svg.append("text").attr("class", "chart-title")
    .attr("x", (width + margin.left + margin.right) / 2).attr("y", 26)
    .text("Side-by-Side: " + (metric === "funds" ? "Expenditures" : "Indirect Costs") + " by Department");

  const depts = grouped.map(d => d.dept);
  const x0 = d3.scaleBand().domain(depts).range([0, width]).padding(0.2);
  const x1 = d3.scaleBand().domain(FISCAL_YEARS).range([0, x0.bandwidth()]).padding(0.08);
  const maxVal = d3.max(grouped, d => d3.max(d.values, v => v.projected)) || 1;
  const y = d3.scaleLinear().domain([0, maxVal * 1.15]).range([height, 0]);

  g.append("g").attr("class", "axis").attr("transform", `translate(0,${{height}})`)
    .call(d3.axisBottom(x0)).selectAll("text").attr("transform", "rotate(-40)").style("text-anchor", "end");
  g.append("g").attr("class", "axis").call(d3.axisLeft(y).ticks(6).tickFormat(formatDollars));

  // Grouped bars: projected (striped) then actual (solid) on top
  const deptG = g.selectAll(".dept-group").data(grouped).enter().append("g")
    .attr("class", "dept-group").attr("transform", d => `translate(${{x0(d.dept)}},0)`);

  // Projected bar (striped, full projected height): only for partial FYs
  deptG.selectAll(".bar-proj").data(d => d.values.filter(v => v.isPartial)).enter().append("rect")
    .attr("class", "bar-proj")
    .attr("x", d => x1(d.fy)).attr("width", x1.bandwidth())
    .attr("y", height).attr("height", 0)
    .attr("fill", d => `url(#stripe-${{FISCAL_YEARS.indexOf(d.fy)}})`)
    .attr("stroke", d => getFyColor(FISCAL_YEARS.indexOf(d.fy)))
    .attr("stroke-width", 1).attr("stroke-dasharray", "3,2")
    .attr("rx", 2)
    .on("mouseover", function(evt, d) {{
      const dept = d3.select(this.parentNode).datum().dept;
      const info = getFyActiveLabel(d.fy);
      showTooltip(evt,
        `<div class="tt-name">${{dept}}</div>` +
        `<div class="tt-dept">${{d.fy}} (${{info}})</div>` +
        `<div class="tt-amount">Actual: ${{formatDollars(d.actual)}}</div>` +
        `<div style="font-size:13px;color:#888">Projected full year: ${{formatDollars(d.projected)}}</div>`);
    }})
    .on("mousemove", positionTooltip)
    .on("mouseout", hideTooltip)
    .transition().duration(500).ease(d3.easeCubicOut)
    .attr("y", d => y(d.projected)).attr("height", d => height - y(d.projected));

  // Actual bar (solid)
  deptG.selectAll(".bar-actual").data(d => d.values).enter().append("rect")
    .attr("class", "bar-actual")
    .attr("x", d => x1(d.fy)).attr("width", x1.bandwidth())
    .attr("y", height).attr("height", 0)
    .attr("fill", d => getFyColor(FISCAL_YEARS.indexOf(d.fy)))
    .attr("rx", 2)
    .on("mouseover", function(evt, d) {{
      d3.select(this).style("opacity", 0.8);
      const dept = d3.select(this.parentNode).datum().dept;
      let ttHtml = `<div class="tt-name">${{dept}}</div>` +
        `<div class="tt-dept">${{d.fy}}</div>` +
        `<div class="tt-amount">${{formatDollars(d.actual)}}</div>`;
      if (d.isPartial) {{
        ttHtml += `<div style="font-size:12px;color:#888;margin-top:4px;border-top:1px solid #eee;padding-top:4px">` +
          `${{getFyActiveLabel(d.fy)}}<br>Projected full year: ${{formatDollars(d.projected)}}</div>`;
      }}
      showTooltip(evt, ttHtml);
    }})
    .on("mousemove", positionTooltip)
    .on("mouseout", function() {{ d3.select(this).style("opacity", 1); hideTooltip(); }})
    .transition().duration(500).ease(d3.easeCubicOut)
    .attr("y", d => y(d.actual)).attr("height", d => height - y(d.actual));

  // Dollar labels: show actual, and projected if partial
  deptG.selectAll(".bar-label").data(d => d.values).enter().append("text")
    .attr("class", "bar-label")
    .attr("x", d => x1(d.fy) + x1.bandwidth() / 2)
    .attr("y", d => y(d.isPartial ? d.projected : d.actual) - 5)
    .attr("text-anchor", "middle")
    .style("font-size", "10px")
    .text(d => {{
      if (d.actual === 0) return "";
      if (d.isPartial) return formatDollars(d.actual) + " \u2192 " + formatDollars(d.projected);
      return formatDollars(d.actual);
    }});

  // Delta labels: compare projected full-year values
  deptG.each(function(d) {{
    if (d.values.length === 2) {{
      const v0 = d.values[0].projected, v1 = d.values[1].projected;
      if (v0 === 0 && v1 === 0) return;
      const pct = v0 !== 0 ? ((v1 - v0) / v0 * 100).toFixed(0) : "N/A";
      const label = pct === "N/A" ? "new" : (pct >= 0 ? "+" + pct + "%" : pct + "%");
      const color = pct === "N/A" ? "#666" : (parseFloat(pct) >= 0 ? "#388E3C" : "#D32F2F");
      const suffix = d.values.some(v => v.isPartial) ? " (proj)" : "";
      d3.select(this).append("text")
        .attr("x", x0.bandwidth() / 2)
        .attr("y", y(Math.max(v0, v1)) - 18)
        .attr("text-anchor", "middle")
        .style("font-size", "11px").style("font-weight", "600").style("fill", color)
        .text(label + suffix);
    }}
  }});

  // Legend
  const legendY = height + 65;
  const legend = g.append("g").attr("transform", `translate(0, ${{legendY}})`);
  FISCAL_YEARS.forEach((fy, i) => {{
    const lg = legend.append("g").attr("transform", `translate(${{i * 120}}, 0)`);
    lg.append("rect").attr("width", 14).attr("height", 14).attr("rx", 2).attr("fill", getFyColor(i));
    const info = FY_ACTIVE_QUARTERS[fy];
    const label = (!info || info.count === 4) ? fy : fy + " (" + info.quarters.map(q => q.toUpperCase()).join("+") + ")";
    lg.append("text").attr("x", 18).attr("y", 11).style("font-size", "12px").text(label);
  }});
  // Projection legend entry
  const hasAnyPartial = FISCAL_YEARS.some(fy => getFyProjectionFactor(fy) > 1);
  if (hasAnyPartial) {{
    const pg = legend.append("g").attr("transform", `translate(${{FISCAL_YEARS.length * 120}}, 0)`);
    pg.append("rect").attr("width", 14).attr("height", 14).attr("rx", 2)
      .attr("fill", "url(#stripe-" + FISCAL_YEARS.findIndex(fy => getFyProjectionFactor(fy) > 1) + ")");
    pg.append("text").attr("x", 18).attr("y", 11).style("font-size", "12px").text("Projected");
  }}
}}

/* ---------- Tab 5: Combined Totals ---------- */
function renderCombinedTotals() {{
  const container = document.getElementById("chartCombinedTotals");
  if (!container) return;
  const topN = parseInt(document.getElementById("ctTopN").value);
  const activeDepts = new Set();
  document.querySelectorAll("#ctDeptFilters input:checked").forEach(cb => activeDepts.add(cb.value));

  // Aggregate per (name, dept) across fiscal years, keeping per-FY breakdown
  // Apply FTE Mode and use projected values for partial FYs
  const activeData = applyFteMode(DATA);
  const agg = {{}};
  activeData.forEach(d => {{
    if (!activeDepts.has(d.department)) return;
    const key = d.name + "|" + d.department;
    if (!agg[key]) agg[key] = {{ name: d.name, dept: d.department, total: 0, byFy: {{}} }};
    const factor = getFyProjectionFactor(d.fiscalYear);
    const projFunds = d.funds * factor;
    agg[key].total += projFunds;
    agg[key].byFy[d.fiscalYear] = (agg[key].byFy[d.fiscalYear] || 0) + projFunds;
  }});

  // Drop $0 totals; same rationale as Top Investigators (clutter without info).
  let sorted = Object.values(agg)
    .filter(d => Math.abs(d.total) >= 1)
    .sort((a, b) => b.total - a.total);
  if (topN > 0) sorted = sorted.slice(0, topN);

  const margin = {{ top: 40, right: 120, bottom: 40, left: 220 }};
  const barHeight = 26, barPad = 4;
  const width = Math.max(200, container.clientWidth - margin.left - margin.right);
  const height = Math.max(300, sorted.length * (barHeight + barPad));

  d3.select(container).select("svg").remove();
  const svg = d3.select(container).append("svg")
    .attr("width", width + margin.left + margin.right)
    .attr("height", height + margin.top + margin.bottom);
  const g = svg.append("g").attr("transform", `translate(${{margin.left}},${{margin.top}})`);

  svg.append("text").attr("class", "chart-title")
    .attr("x", (width + margin.left + margin.right) / 2).attr("y", 26)
    .text("Combined Totals: Top " + sorted.length + " Investigators");

  const maxVal = d3.max(sorted, d => d.total) || 1;
  const x = d3.scaleLinear().domain([0, maxVal * 1.15]).range([0, width]);
  const y = d3.scaleBand().domain(sorted.map(d => d.name + "|" + d.dept))
    .range([0, height]).padding(0.15);

  g.append("g").attr("class", "axis").attr("transform", `translate(0,${{height}})`)
    .call(d3.axisBottom(x).ticks(6).tickFormat(formatDollars));

  // Stacked horizontal bars by fiscal year.
  // Investigators with a negative combined total render no bars at all —
  // their (red) name + amount label conveys the correction without
  // misleading positive segments from individual fiscal years.
  sorted.forEach(inv => {{
    if (inv.total < 0) return;
    const key = inv.name + "|" + inv.dept;
    const groupHighlight = inGroup(inv.name);
    let cum = 0;
    FISCAL_YEARS.forEach((fy, fi) => {{
      const val = inv.byFy[fy] || 0;
      if (val <= 0) {{ cum += val; return; }}
      g.append("rect")
        .attr("x", x(cum)).attr("y", y(key))
        .attr("width", 0).attr("height", y.bandwidth())
        .attr("fill", getFyColor(fi)).attr("rx", 2)
        .attr("stroke", groupHighlight ? GROUP_COLOR : "none")
        .attr("stroke-width", groupHighlight ? 2 : 0)
        .on("mouseover", function(evt) {{
          d3.select(this).style("opacity", 0.8);
          const groupLabel = groupTag(inv.name);
          showTooltip(evt,
            `<div class="tt-name">${{inv.name}}</div>` +
            `<div class="tt-dept">${{inv.dept}} \u2014 ${{fy}}${{groupLabel}}</div>` +
            `<div class="tt-amount">${{formatDollars(val)}}</div>` +
            `<div style="font-size:12px;color:#888;margin-top:4px;border-top:1px solid #eee;padding-top:4px">` +
            `Total: ${{formatDollars(inv.total)}}</div>`);
        }})
        .on("mousemove", positionTooltip)
        .on("mouseout", function() {{ d3.select(this).style("opacity", 1); hideTooltip(); }})
        .transition().duration(500).ease(d3.easeCubicOut)
        .attr("width", x(cum + val) - x(cum));
      cum += val;
    }});
  }});

  // Name labels: red for net-negative investigators (no bar rendered for them)
  g.selectAll(".y-label").data(sorted).enter().append("text")
    .attr("class", "y-label").attr("x", -8)
    .attr("y", d => y(d.name + "|" + d.dept) + y.bandwidth() / 2)
    .attr("dy", "0.35em").attr("text-anchor", "end")
    .style("font-size", "11px")
    .style("fill", d => d.total < 0 ? "#d32f2f"
                       : (inGroup(d.name) ? GROUP_COLOR : "#555"))
    .style("font-weight", d => (d.total < 0 || inGroup(d.name)) ? "600" : "400")
    .each(function(d) {{
      const el = d3.select(this);
      if (inGroup(d.name)) {{
        el.append("tspan").attr("font-weight", "700").text("\u25c6 ");
      }}
      el.append("tspan").text(d.name + " (" + d.dept + ")");
    }});

  // Dollar labels: red and anchored at the bar origin when total is negative,
  // since x(d.total) would fall off-canvas to the left.
  g.selectAll(".bar-label").data(sorted).enter().append("text")
    .attr("class", "bar-label")
    .attr("x", d => d.total < 0 ? 4 : x(d.total) + 6)
    .attr("y", d => y(d.name + "|" + d.dept) + y.bandwidth() / 2)
    .attr("dy", "0.35em").style("font-size", "11px")
    .style("fill", d => d.total < 0 ? "#d32f2f" : "#333")
    .style("font-weight", d => d.total < 0 ? "600" : "400")
    .text(d => formatDollars(d.total));

  // Legend
  const legend = g.append("g").attr("transform", `translate(${{width - FISCAL_YEARS.length * 80}}, -10)`);
  FISCAL_YEARS.forEach((fy, i) => {{
    const lg = legend.append("g").attr("transform", `translate(${{i * 80}}, 0)`);
    lg.append("rect").attr("width", 14).attr("height", 14).attr("rx", 2).attr("fill", getFyColor(i));
    lg.append("text").attr("x", 18).attr("y", 11).style("font-size", "12px").text(fy);
  }});
}}

/* ---------- Tab 6: Trends ---------- */
function renderTrends() {{
  const container = document.getElementById("chartTrends");
  if (!container) return;
  const metric = document.getElementById("trendMetric").value;
  const activeDepts = new Set();
  document.querySelectorAll("#trendDeptFilters input:checked").forEach(cb => activeDepts.add(cb.value));

  const activeData = applyFteMode(DATA);
  const quarters = ["q1", "q2", "q3", "q4"];
  const qLabels = {{ q1: "Q1", q2: "Q2", q3: "Q3", q4: "Q4" }};

  // Build timeline: ordered list of FY-Q points that have data
  const timeline = [];
  const fyBoundaries = []; // x-positions for vertical FY separator lines
  FISCAL_YEARS.forEach(fy => {{
    const activeQs = FY_ACTIVE_QUARTERS[fy] ? FY_ACTIVE_QUARTERS[fy].quarters : quarters;
    activeQs.forEach(q => timeline.push({{ fy, q, label: fy + " " + qLabels[q], key: fy + "|" + q }}));
  }});

  // Mark FY boundaries (indices where FY changes)
  for (let i = 1; i < timeline.length; i++) {{
    if (timeline[i].fy !== timeline[i - 1].fy) fyBoundaries.push(i);
  }}

  // Aggregate per (dept, fy, q): use per-quarter data from metric
  // For "funds" use q1-q4 directly; for "indirect" scale proportionally
  const agg = {{}};
  const collegeTotals = {{}};
  activeData.forEach(d => {{
    if (!activeDepts.has(d.department)) return;
    quarters.forEach(q => {{
      if (!("q1" in d)) return;
      const qFunds = d[q] || 0;
      let val;
      if (metric === "funds") {{
        val = qFunds;
      }} else {{
        // Scale indirect proportionally to this quarter's share
        const ratio = d.funds !== 0 ? qFunds / d.funds : 0;
        val = d[metric] * ratio;
      }}
      const key = d.department + "|" + d.fiscalYear + "|" + q;
      agg[key] = (agg[key] || 0) + val;
      const tKey = d.fiscalYear + "|" + q;
      collegeTotals[tKey] = (collegeTotals[tKey] || 0) + val;
    }});
  }});

  // Build line data: one line per dept, points along timeline
  const deptSet = new Set();
  Object.keys(agg).forEach(k => deptSet.add(k.split("|")[0]));
  const lines = [...deptSet].map(dept => ({{
    dept,
    points: timeline.map(t => ({{
      ...t,
      val: agg[dept + "|" + t.key] || 0
    }}))
  }}));
  lines.sort((a, b) => {{
    const aTotal = a.points.reduce((s, p) => s + p.val, 0);
    const bTotal = b.points.reduce((s, p) => s + p.val, 0);
    return bTotal - aTotal;
  }});

  // College total line
  lines.push({{
    dept: "College Total",
    points: timeline.map(t => ({{
      ...t,
      val: collegeTotals[t.key] || 0
    }}))
  }});

  const margin = {{ top: 50, right: 160, bottom: 80, left: 80 }};
  const width = Math.max(400, container.clientWidth - margin.left - margin.right);
  const height = 400;

  d3.select(container).select("svg").remove();
  const svg = d3.select(container).append("svg")
    .attr("width", width + margin.left + margin.right)
    .attr("height", height + margin.top + margin.bottom);
  const g = svg.append("g").attr("transform", `translate(${{margin.left}},${{margin.top}})`);

  svg.append("text").attr("class", "chart-title")
    .attr("x", (width + margin.left + margin.right) / 2).attr("y", 26)
    .text("Trends: " + (metric === "funds" ? "Expenditures" : "Indirect Costs") + " by Quarter");

  const xDomain = timeline.map(t => t.key);
  const x = d3.scalePoint().domain(xDomain).range([0, width]).padding(0.15);
  const maxVal = d3.max(lines, l => d3.max(l.points, p => p.val)) || 1;
  const y = d3.scaleLinear().domain([0, maxVal * 1.15]).range([height, 0]);

  // X axis with quarter labels
  const xAxis = g.append("g").attr("class", "axis").attr("transform", `translate(0,${{height}})`)
    .call(d3.axisBottom(x).tickFormat(key => {{
      const parts = key.split("|");
      return qLabels[parts[1]];
    }}));
  xAxis.selectAll("text").style("font-size", "11px");

  // FY labels below quarter labels
  let prevFy = null;
  let fyStart = 0;
  timeline.forEach((t, i) => {{
    if (t.fy !== prevFy) {{
      if (prevFy !== null) {{
        // Label the previous FY group
        const startX = x(timeline[fyStart].key);
        const endX = x(timeline[i - 1].key);
        g.append("text")
          .attr("x", (startX + endX) / 2).attr("y", height + 45)
          .attr("text-anchor", "middle")
          .style("font-size", "13px").style("font-weight", "600").style("fill", "#555")
          .text(prevFy);
      }}
      fyStart = i;
      prevFy = t.fy;
    }}
  }});
  // Last FY group label
  if (prevFy !== null) {{
    const startX = x(timeline[fyStart].key);
    const endX = x(timeline[timeline.length - 1].key);
    g.append("text")
      .attr("x", (startX + endX) / 2).attr("y", height + 45)
      .attr("text-anchor", "middle")
      .style("font-size", "13px").style("font-weight", "600").style("fill", "#555")
      .text(prevFy);
  }}

  g.append("g").attr("class", "axis").call(d3.axisLeft(y).ticks(6).tickFormat(formatDollars));
  g.append("text").attr("class", "axis").attr("transform", "rotate(-90)")
    .attr("y", -65).attr("x", -height / 2).attr("text-anchor", "middle")
    .style("font-size", "13px").text(metric === "funds" ? "Expenditures ($)" : "Indirect Cost ($)");

  const lineFn = d3.line().x(d => x(d.key)).y(d => y(d.val)).curve(d3.curveMonotoneX);

  lines.forEach((l, li) => {{
    const color = l.dept === "College Total" ? "#333" : getDeptColor(l.dept);
    const strokeWidth = l.dept === "College Total" ? 3 : 2;
    const isCollegeTotal = l.dept === "College Total";

    // Line path
    g.append("path").datum(l.points)
      .attr("fill", "none").attr("stroke", color)
      .attr("stroke-width", strokeWidth)
      .attr("stroke-dasharray", isCollegeTotal ? "8,4" : "none")
      .attr("d", lineFn);

    // Dots
    g.selectAll(".dot-" + li).data(l.points).enter().append("circle")
      .attr("class", "dot-" + li)
      .attr("cx", d => x(d.key)).attr("cy", d => y(d.val))
      .attr("r", isCollegeTotal ? 5 : 4)
      .attr("fill", color).attr("stroke", "#fff").attr("stroke-width", 2)
      .on("mouseover", function(evt, d) {{
        d3.select(this).attr("r", 7);
        showTooltip(evt,
          `<div class="tt-name">${{l.dept}}</div>` +
          `<div class="tt-dept">${{d.label}}</div>` +
          `<div class="tt-amount">${{formatDollars(d.val)}}</div>`);
      }})
      .on("mousemove", positionTooltip)
      .on("mouseout", function() {{
        d3.select(this).attr("r", isCollegeTotal ? 5 : 4);
        hideTooltip();
      }});

    // Right-side label
    const lastPt = l.points[l.points.length - 1];
    g.append("text")
      .attr("x", x(lastPt.key) + 10).attr("y", y(lastPt.val))
      .attr("dy", "0.35em").style("font-size", "11px")
      .style("font-weight", isCollegeTotal ? "700" : "500")
      .style("fill", color).text(l.dept);
  }});

  // Vertical FY boundary lines: rendered last so they're on top
  fyBoundaries.forEach(idx => {{
    const xPos = (x(timeline[idx - 1].key) + x(timeline[idx].key)) / 2;
    g.append("line")
      .attr("x1", xPos).attr("x2", xPos)
      .attr("y1", -5).attr("y2", height + 5)
      .attr("stroke", "#1a237e").attr("stroke-width", 2.5)
      .attr("stroke-dasharray", "8,4");
    // FY boundary label at top
    g.append("text")
      .attr("x", xPos).attr("y", -12)
      .attr("text-anchor", "middle")
      .style("font-size", "11px").style("font-weight", "700").style("fill", "#1a237e")
      .text(timeline[idx - 1].fy + " | " + timeline[idx].fy);
  }});
}}

/* ---------- Quarter selector ---------- */
const quarterEl = document.getElementById("quarterSelect");
if (quarterEl) {{
  quarterEl.addEventListener("change", () => {{
    if (topInvState.svg) {{ topInvState.svg.remove(); topInvState.svg = null; }}
    renderTopInvestigators();
    renderDeptTotals();
    renderIndirectBreakdown();
  }});
}}

/* ---------- Initial render ---------- */
renderTopInvestigators();
renderDeptTotals();
renderIndirectBreakdown();
if (IS_MULTI_YEAR) {{
  renderSideBySide();
  renderCombinedTotals();
  renderTrends();
}}
</script>
</body>
</html>"""

    outPath = outputDir / "dashboard.html"
    outPath.write_text(html, encoding="utf-8")
    return str(outPath)


def main():
    """CLI entry point. Reads combined Excel data and generates plots/dashboard."""
    parser = argparse.ArgumentParser(
        description="Generate summary plots from combined grant expenditure output."
    )
    parser.add_argument("input_file", help="Path to the combined Excel file (e.g. COE-Combined-Q1.xlsx)")
    parser.add_argument("--top", type=int, default=20,
                        help="Number of investigators in top-N chart (default: 20)")
    parser.add_argument("--format", dest="fmt", default="all",
                        choices=["png", "pdf", "html", "dashboard", "all"],
                        help="Output format: png, pdf, html, dashboard, or all (default: all)")
    parser.add_argument("-o", "--output-dir", default=".",
                        help="Directory for output files (default: current directory)")

    args = parser.parse_args()

    inputPath = Path(args.input_file)
    if not inputPath.exists():
        print(f"Error: Input file not found: {inputPath}", file=sys.stderr)
        sys.exit(1)

    outputDir = Path(args.output_dir)
    outputDir.mkdir(parents=True, exist_ok=True)

    print(f"Reading {inputPath}...")
    data = readCombinedData(inputPath)
    print(f"  {len(data)} investigators loaded")

    # Generate all three plots
    print("Generating plots...")
    mplTopInv, pltTopInv = plotTopInvestigators(data, topN=args.top)
    mplDeptTot, pltDeptTot = plotDeptTotals(data)
    mplIndirect, pltIndirect = plotIndirectBreakdown(data)

    saved = []

    # PNG output
    if args.fmt in ("png", "all"):
        for fig, name in [(mplTopInv, "topInvestigators"),
                          (mplDeptTot, "deptTotals"),
                          (mplIndirect, "indirectBreakdown")]:
            path = outputDir / f"{name}.png"
            fig.savefig(path, dpi=150, bbox_inches="tight")
            saved.append(str(path))

    # PDF output (all three in one multi-page PDF)
    if args.fmt in ("pdf", "all"):
        pdfPath = outputDir / "summary.pdf"
        with PdfPages(pdfPath) as pdf:
            for fig in [mplTopInv, mplDeptTot, mplIndirect]:
                pdf.savefig(fig, bbox_inches="tight")
        saved.append(str(pdfPath))

    # HTML output (interactive Plotly)
    if args.fmt in ("html", "all"):
        for pFig, name in [(pltTopInv, "topInvestigators"),
                           (pltDeptTot, "deptTotals"),
                           (pltIndirect, "indirectBreakdown")]:
            path = outputDir / f"{name}.html"
            pFig.write_html(str(path))
            saved.append(str(path))

    # Dashboard (single-page tabbed HTML)
    if args.fmt in ("html", "dashboard", "all"):
        dashPath = writeDashboard(data, outputDir)
        saved.append(dashPath)

    plt.close("all")

    print(f"Saved {len(saved)} files:")
    for f in saved:
        print(f"  {f}")


if __name__ == "__main__":
    main()
