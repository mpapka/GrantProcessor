# Grant Expenditure Processor

Tools for parsing university grant expenditure data and generating interactive
visualizations. Built for quarterly COE (College of Engineering) financial
reports, but adaptable to any institution that follows the same spreadsheet
layout.

**Author:** Michael Papka

## Overview

| Script | Purpose |
|--------|---------|
| `grantProcessor.py` | Parse raw quarterly Excel files into clean per-department or cross-department summaries with indirect cost distributions |
| `plotGrantSummary.py` | Generate static plots (PNG/PDF) and an interactive D3.js dashboard from the combined summary |
| `checkDashboard.py` | Run sanity checks on the combined Excel output to verify the dashboard inputs are internally consistent |

## Requirements

- Python 3.8+
- `openpyxl`: Excel reading/writing
- `matplotlib`: static chart generation (PNG/PDF)
- `plotly`: standalone interactive HTML charts

```bash
pip install openpyxl matplotlib plotly
```

The interactive dashboard (`dashboard.html`) uses **D3.js v7** loaded from CDN
and has no additional Python dependencies.

## Quick Start

An example input file (`Example-Q4AY25.xlsx`) with fictitious data is included
so you can try the full pipeline immediately:

```bash
# Step 1: Process the raw input into a combined summary
python grantProcessor.py Example-Q4AY25.xlsx -d all -q full-year --combined \
    -o Example-Combined.xlsx

# Step 2: Generate the interactive dashboard
python plotGrantSummary.py Example-Combined.xlsx --format dashboard

# Step 3: Open in your browser (no web server needed)
open dashboard.html        # macOS
xdg-open dashboard.html    # Linux
start dashboard.html       # Windows
```

### Multi-Year Pipeline

Pass multiple quarterly files to produce a single combined output spanning
several fiscal years. Each file is auto-tagged with its fiscal year (e.g. FY25,
FY26) based on the FY summary row found inside the sheet:

```bash
# Combine two full-year files into one cross-year summary
python grantProcessor.py COE-Q4AY25.xlsx FY26Qtr2.xlsx \
    -d all -q full-year --combined \
    -o COE-Combined-FY25-FY26.xlsx

# Generate a multi-year dashboard (adds side-by-side and trend tabs)
python plotGrantSummary.py COE-Combined-FY25-FY26.xlsx --format dashboard
open dashboard.html
```

## Source Data Format

The input file contains a single sheet organized into department sections:

- **Department headers**: ALL-CAPS text in column B (e.g., `COMPUTER SCIENCE`)
- **Investigator rows**: name in column B, grant expenditures in columns G-J:
  - Column G: Q1 (Jul-Sep)
  - Column H: Q2 (Oct-Dec)
  - Column I: Q3 (Jan-Mar)
  - Column J: Q4 (Apr-Jun)
- **Subtotal rows**: column B empty, appear after multi-grant investigators
- **FY summary rows**: `FY25`, `FY26`, etc. mark the end of each section

---

## grantProcessor.py

### Usage

```
python grantProcessor.py <input_file> [<input_file2> ...] [options]
```

One or more raw quarterly Excel files can be supplied. When multiple files are
provided each is tagged with the fiscal year detected inside the sheet, and the
combined output gains a `FiscalYear` column.

### Options

| Flag | Default | Description |
|------|---------|-------------|
| `-d`, `--department` | `COMPUTER SCIENCE` | Department name (case-insensitive) or `all` |
| `-q`, `--quarter` | `Q1` | `Q1`, `Q2`, `Q3`, `Q4`, or `full-year` |
| `-o`, `--output` | auto-generated | Output file path |
| `-c`, `--combined` | off | Single-sheet mode with Department column (implies `all`) |
| `--indirect-rate` | `0.56` | F&A indirect cost rate |
| `--campus-rate` | `0.448` | Campus share of indirect |
| `--ovcr-rate` | `0.07` | OVCR share of indirect |
| `--coe-rate` | `0.275` | COE share of indirect |
| `--dept-rate` | `0.20` | Department share of indirect |

### Output Columns

| Column | Description |
|--------|-------------|
| Department | Abbreviation (combined mode only) |
| Name | Investigator name |
| Funds | Total expenditures for the selected quarter(s) |
| Percentage | Share of total (department or college-wide) |
| Indirect | `Funds * indirect_rate` |
| Campus / OVCR / COE / Dept | Splits of the indirect amount |
| Q1-Q4 Funds | Per-quarter breakdown (full-year combined mode only) |

### Examples

```bash
# Single department, single quarter (defaults)
python grantProcessor.py COE-Q1AY26.xlsx
# -> CS-Expenditures-Q1.xlsx

# Specific department and quarter
python grantProcessor.py COE-Q1AY26.xlsx -d "CHEMICAL ENGINEERING" -q Q2
# -> ChE-Expenditures-Q2.xlsx

# All departments, one sheet each
python grantProcessor.py COE-Q1AY26.xlsx -d all -q Q1
# -> COE-Expenditures-Q1.xlsx (sheets: ERC, MIE, BME, ...)

# Full-year combined (all departments, single sheet, includes Q1-Q4 columns)
python grantProcessor.py COE-Q4AY25.xlsx -d all -q full-year --combined
# -> COE-Combined-FY25-full-year.xlsx

# Multi-year combined (two input files, auto-tagged FY25 / FY26)
python grantProcessor.py COE-Q4AY25.xlsx FY26Qtr2.xlsx \
    -d all -q full-year --combined
# -> COE-Combined-FY25-FY26-full-year.xlsx

# Custom indirect rates
python grantProcessor.py COE-Q1AY26.xlsx --indirect-rate 0.60 --campus-rate 0.45
```

### Department Abbreviations

New departments are auto-detected from the input file. Built-in abbreviations:

| Full Name | Abbreviation |
|-----------|-------------|
| COMPUTER SCIENCE | CS |
| MECHANICAL AND INDUSTRIAL ENGINEERING | MIE |
| BIOMEDICAL ENGINEERING | BME |
| CHEMICAL ENGINEERING | ChE |
| CIVIL AND MATERIAL ENGINEERING | CME |
| ELECTRICAL AND COMPUTER ENGINEERING | ECE |
| ENERGY RESOURCE CENTER | ERC |

ADMINISTRATION and COLLEGE TOTAL sections are automatically skipped.

---

## plotGrantSummary.py

### Usage

```
python plotGrantSummary.py <combined_file> [options]
```

### Faculty Groups

Highlight the members of a lab, center, or any other grouping. Copy
`facultyGroups.example.csv` to `facultyGroups.csv` in the working directory (or
alongside `plotGrantSummary.py` as a fallback) and list your own groups. The
sample uses fictional labs and the fictional investigators from
`Example-Q4AY25.xlsx`:

```csv
name,group
# One line per membership: "Last, First",Group
Chen, Wei,Photonics Lab
Gupta, Priya,Photonics Lab
Nakamura, Yuki,Photonics Lab
Kim, Soo-Young,Coastal Systems Lab
Nakamura, Yuki,Coastal Systems Lab
```

The group is read from the last comma on each line, so names keep their own
comma ("Last, First"); group names cannot contain commas. An investigator in
several groups gets one line per group. Lines starting with `#`, the header
row, and blank lines are ignored. Names must match the grant data exactly.

When `plotGrantSummary.py` runs it embeds the groups into the dashboard HTML.
Pick a group from the **Group** menu in the dashboard header to highlight its
members (one group at a time; **None** turns highlighting off):

- **Top Investigators**: teal border on bar, ◆ badge prefix on name label
- **Department Totals**: members render in the department's complementary
  color and stack at the bottom of each bar
- **Combined Totals** (multi-year): teal border and teal label for member rows
- Hover tooltips tag members with the group name

Highlighting **does not filter data**. Names in the CSV that don't appear in the
dataset (e.g. members in another college) are silently inert in the dashboard,
and `checkDashboard.py` reports them as warnings. This lets you keep one
canonical set of groups across multiple combined files.

### FTE Mode (Partial Appointments)

Some investigators hold less than a full appointment in the reporting unit, so
their raw expenditures understate their activity relative to full-time faculty.
Copy `facultyAppointments.example.csv` to `facultyAppointments.csv` (same lookup
locations as the groups file) and list each investigator below 100% with their
appointment percentage:

```csv
name,appointment
# "Last, First",percent  (percent of a full appointment, 1 to 100)
Nakamura, Yuki,50
Kim, Soo-Young,25
```

The percentage is read from the last comma on each line, so names keep their own
comma. Lines with a missing or out-of-range percentage are skipped with a warning.

Toggle **FTE Mode** in the dashboard header to scale each listed investigator to a
full-time equivalent: every value (funds, indirect splits, quarters) is multiplied
by 100 / percent, so a 25% appointment is scaled by 4 and a 50% appointment by 2.
All charts update together. Like group highlighting, it changes only the in-browser view and
never the underlying Excel data. `checkDashboard.py` warns about listed names that
match no row in the data.

### Options

| Flag | Default | Description |
|------|---------|-------------|
| `--top` | `20` | Number of investigators in the top-N chart |
| `--format` | `all` | `png`, `pdf`, `html`, `dashboard`, or `all` |
| `-o`, `--output-dir` | `.` | Directory for output files |

### Generated Outputs

| Output | Description |
|--------|-------------|
| `topInvestigators.png` | Horizontal bar chart of top-N investigators |
| `deptTotals.png` | Vertical bar chart of department totals |
| `indirectBreakdown.png` | Stacked bar chart of indirect cost splits |
| `summary.pdf` | All three charts in one multi-page PDF |
| `*.html` (individual) | Interactive Plotly versions of each chart |
| `dashboard.html` | Self-contained D3.js interactive dashboard |

### Interactive Dashboard

The dashboard is a single HTML file with no server requirements. It loads
D3.js v7 from CDN and embeds all data inline as JSON. Features:

- **Three tabbed views**: Top Investigators, Department Totals, Indirect Breakdown
- **Top-N selector**: 5 / 10 / 15 / 20 / 30 / All
- **Name search**: type any part of a name to filter the Top Investigators chart instantly, bypassing the top-N limit
- **Sort toggle**: by Funds or by Department
- **Department filter**: checkboxes to show/hide departments
- **Quarter / year selector**: when the combined file includes per-quarter data
  (generated with `-q full-year`), a dropdown lets you slice the view. Despite
  its label ("Quarter") the dropdown is a combined fiscal-year + quarter filter:

  | Option | Meaning |
  |--------|---------|
  | `Full Year (All)` | All loaded data: every FY combined |
  | `FY25 Full Year` | All four quarters of FY25 only |
  | `FY25 Q1 (Jul–Sep)` | One quarter; UIC FY uses Jul–Jun, so Q1 = Jul–Sep |
  | `FY26 Full Year` | All FY26 data **available** (partial years show fewer quarters) |

  Quarters with no data don't appear in the list. Single-year files show only
  `Full Year (All)` plus the four `Q1`–`Q4` options.
- **Multi-year tabs** (multi-file input only): Side-by-Side comparison,
  Combined Totals, and Trends tabs appear automatically when the data spans
  more than one fiscal year
- **Animated transitions**: bars animate smoothly when toggling departments,
  changing top-N, or switching sort order
- **Hover tooltips**: exact dollar amounts and investigator details
- **Department Totals**: each department bar is stacked by individual
  investigator with shaded gradients; negative corrections (if any) appear
  as red segments. With a **Group** selected, its members render in the
  department's complementary color (HSL hue + 180°) and stack at the
  bottom of the bar (anchored at $0) so the group's contribution to each
  department is directly readable from the y-axis.
- **Statistics row**: PI count, average, and median displayed below each
  department bar
- **Zero-dollar rows excluded**: investigators with $0 funds are filtered
  out of Top Investigators and Combined Totals; they add vertical
  clutter without conveying information.
- **Negative net totals**: in Top Investigators and Combined Totals,
  rows with a negative net amount render no bar; the faculty name and
  dollar amount appear in red instead. (Department Totals still shows
  red downward segments because negatives there explain the gap between
  gross and net dept totals.)
- **Multi-year row keys**: in multi-year files with "Full Year (All)"
  selected, Top Investigators shows a distinct row per (investigator,
  department, FY): labels include the FY suffix so two FYs for the
  same person don't collapse into a single y-band with overlapping bars.
- **Validation**: prints a count of loaded investigators on every run and
  warns by name if any rows were skipped
- **Responsive**: charts redraw on browser resize

### Examples

```bash
# Full pipeline: single year, process + dashboard
python grantProcessor.py COE-Q4AY25.xlsx -d all -q full-year --combined
python plotGrantSummary.py COE-Combined-FY25-full-year.xlsx --format dashboard
open dashboard.html

# Multi-year dashboard
python grantProcessor.py COE-Q4AY25.xlsx FY26Qtr2.xlsx \
    -d all -q full-year --combined
python plotGrantSummary.py COE-Combined-FY25-FY26-full-year.xlsx --format dashboard
open dashboard.html

# All output formats (PNG + PDF + HTML + dashboard)
python plotGrantSummary.py COE-Combined-Q1.xlsx

# Top 10 investigators, PNG only
python plotGrantSummary.py COE-Combined-Q1.xlsx --top 10 --format png

# Dashboard to a specific directory
python plotGrantSummary.py COE-Combined-Q1.xlsx --format dashboard -o reports/
```

---

## checkDashboard.py

A standalone sanity checker for the combined Excel file that feeds the
dashboard. Run it after `grantProcessor.py` (and any time you suspect drift
between the source and the dashboard view) to catch arithmetic, totals, and
group and appointment CSV issues before publishing.

### Usage

```bash
# Internal-consistency checks only
python checkDashboard.py COE-Combined-FY25-FY26-full-year.xlsx

# With explicit group and appointment file paths
python checkDashboard.py COE-Combined-Q1.xlsx --groups facultyGroups.csv \
    --appointments facultyAppointments.csv

# Cross-check against the raw source files (recommended)
python checkDashboard.py COE-Combined-FY25-FY26-full-year.xlsx \
    --source COE-Q4AY25.xlsx FY26Qtr2.xlsx

# Counts only, suppress per-failure detail
python checkDashboard.py COE-Combined-Q1.xlsx --quiet
```

### Checks performed

| Check | What it verifies |
|-------|------------------|
| **Indirect = Funds × rate** | Every row's `Indirect` equals `Funds × rate`, where the rate is parsed from the column header (e.g. `Indirect (56%)`). |
| **Indirect splits consistent** | Each row's `Campus + OVCR + COE + Dept` is the same fraction of `Indirect`. The four splits intentionally don't sum to 100% of indirect (defaults sum to 99.3%); this check verifies the ratio is uniform across rows, not that it equals 1.0. |
| **Q1 + Q2 + Q3 + Q4 = Funds** | Quarterly columns reconcile to the annual total (full-year files only). |
| **Total row = sum(rows)** | The bottom `Total` row matches the sum of every investigator row for funds, indirect, and all four splits. |
| **Percentage column sums to 100%** | The `Percentage` values across the entire table sum to ≈ 1.0. For multi-year files this is a single sum across all rows, since each percentage is computed against the multi-year denominator (not per-FY). |
| **Combined matches raw source FY summary rows** | (when `--source` is supplied) For each (FY, department) the sum of investigator Q1–Q4 values in the combined output is compared against the **FY summary row** inside the raw quarterly file (e.g. the `FY25` row inside the ERC section, columns G–J). The summary row is the source author's hand-entered ground truth, so it provides an independent reference that catches `grantProcessor.py` mis-parses (missed investigators, mis-attributed departments, double-counted subtotals). Departments missing an FY summary row in the source are also flagged. |
| **Group CSV name resolution** | Every name in `facultyGroups.csv` appears in the data. **Warning, not failure**: names with no match (e.g. faculty in another college) are surfaced so typos are caught, but the run still passes. |
| **Appointment CSV name resolution** | Every name in `facultyAppointments.csv` appears in the data. **Warning, not failure**: an unmatched name would leave that investigator unscaled in FTE mode. |

### Exit codes

- `0`: all checks passed (warnings allowed)
- `1`: at least one hard failure
- `2`: input file not found

### Output

Each check prints `[PASS]`, `[WARN]`, or `[FAIL]` plus a one-line summary.
By default the first ten failure details per check are shown; pass `--quiet`
for counts only. Tolerances: $1.00 per row for dollar checks, 1% for the
summed-percentage check.

### Internal vs source validation

The first five checks (always run) validate **internal consistency** of the
combined output: the dashboard view is self-coherent, formulas and totals
add up. They cannot detect a bug where `grantProcessor.py` mis-parsed the
raw source in a way that produced a self-consistent but wrong combined file.

The `--source` cross-check is the only check that verifies the combined
output against an **independent reference** (the FY summary rows that the
source author hand-entered into the raw quarterly file). Run it whenever
the raw inputs change or you suspect a parsing regression.

---

## License

MIT
