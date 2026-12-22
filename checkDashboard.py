#!/usr/bin/env python3
"""
Dashboard Sanity Checker

Verifies internal consistency of the combined Excel output produced by
grantProcessor.py, the same file plotGrantSummary.py reads to build the
dashboard. Catches arithmetic drift, broken indirect splits, missing
quarters, group and appointment CSV typos, and Total-row mismatches
before they confuse a viewer.

Usage:
    python checkDashboard.py COE-Combined-FY25-FY26-full-year.xlsx
    python checkDashboard.py COE-Combined-Q1.xlsx --groups facultyGroups.csv
"""

import argparse
import re
import sys
from pathlib import Path

import openpyxl

from plotGrantSummary import readFacultyGroups, readFacultyAppointments
from grantProcessor import (
    findDepartments,
    findFySummaryRow,
    getDeptAbbreviation,
    parseInputSpec,
    SKIP_DEPARTMENTS,
    QUARTER_COLUMNS,
)


DOLLAR_TOL = 1.00     # per-row $ slack for arithmetic checks
PCT_TOL = 0.01        # 1% slack on summed percentages


def parseRatePercent(headerText):
    """Extract the numeric rate from a header like 'Indirect (56%)'.

    Returns the rate as a float (e.g. 0.56), or None if no percent is found.
    """
    if not headerText:
        return None
    m = re.search(r"(\d+(?:\.\d+)?)\s*%", str(headerText))
    return float(m.group(1)) / 100 if m else None


def loadCombined(filePath):
    """Read the Combined sheet into a list of dicts and a Total row.

    Returns (rows, totalRow, indirectRate, hasFy, hasQuarters).
    """
    wb = openpyxl.load_workbook(filePath, data_only=True)
    ws = wb["Combined"]

    hasFy = str(ws.cell(row=1, column=1).value or "").strip() == "FiscalYear"
    co = 1 if hasFy else 0
    indirectRate = parseRatePercent(ws.cell(row=1, column=5 + co).value)
    hasQuarters = str(ws.cell(row=1, column=10 + co).value or "").startswith("Q1")

    rows = []
    totalRow = None
    for rowNum in range(2, ws.max_row + 1):
        dept = ws.cell(row=rowNum, column=1 + co).value
        name = ws.cell(row=rowNum, column=2 + co).value
        if dept is None and name is None:
            continue
        # Total row: "Total" appears in the Department column with empty Name
        isTotal = (isinstance(dept, str) and dept.strip().lower() == "total")
        record = {
            "rowNum": rowNum,
            "fiscalYear": (ws.cell(row=rowNum, column=1).value if hasFy else None),
            "department": dept,
            "name": str(name).strip() if name else "",
            "funds": ws.cell(row=rowNum, column=3 + co).value or 0,
            "percentage": ws.cell(row=rowNum, column=4 + co).value or 0,
            "indirect": ws.cell(row=rowNum, column=5 + co).value or 0,
            "campus": ws.cell(row=rowNum, column=6 + co).value or 0,
            "ovcr": ws.cell(row=rowNum, column=7 + co).value or 0,
            "coe": ws.cell(row=rowNum, column=8 + co).value or 0,
            "dept": ws.cell(row=rowNum, column=9 + co).value or 0,
        }
        if hasQuarters:
            record["q1"] = ws.cell(row=rowNum, column=10 + co).value or 0
            record["q2"] = ws.cell(row=rowNum, column=11 + co).value or 0
            record["q3"] = ws.cell(row=rowNum, column=12 + co).value or 0
            record["q4"] = ws.cell(row=rowNum, column=13 + co).value or 0
        if isTotal:
            totalRow = record
        elif name is not None:
            rows.append(record)

    wb.close()
    return rows, totalRow, indirectRate, hasFy, hasQuarters


class CheckResult:
    """Accumulates pass/fail/warn counts and messages by check name.

    Severity:
      - "fail": real consistency violation; non-zero exit
      - "warn": worth surfacing (e.g. unmatched group member) but not a hard failure
    """

    def __init__(self):
        self.checks = []  # list of (name, severity, passed, messages)

    def add(self, name, messages, severity="fail"):
        self.checks.append((name, severity, len(messages) == 0, messages))

    def summary(self):
        passed = sum(1 for _, _, ok, _ in self.checks if ok)
        warns = sum(1 for _, sev, ok, _ in self.checks if not ok and sev == "warn")
        fails = sum(1 for _, sev, ok, _ in self.checks if not ok and sev == "fail")
        return passed, warns, fails, len(self.checks)

    def report(self, verbose):
        print()
        print("=" * 70)
        print("Sanity Check Report")
        print("=" * 70)
        for name, severity, ok, messages in self.checks:
            mark = "PASS" if ok else ("WARN" if severity == "warn" else "FAIL")
            extra = "" if ok else f" ({len(messages)} issue(s))"
            print(f"  [{mark}] {name}{extra}")
            if not ok and verbose:
                for m in messages[:10]:
                    print(f"        - {m}")
                if len(messages) > 10:
                    print(f"        … and {len(messages) - 10} more")
        passed, warns, fails, total = self.summary()
        print("-" * 70)
        print(f"Result: {passed}/{total} checks passed, {warns} warning(s), {fails} failure(s)")
        print("=" * 70)


def checkIndirectFormula(rows, indirectRate, result):
    """Indirect ≈ Funds * indirectRate per row."""
    failures = []
    if indirectRate is None:
        result.add("Indirect = Funds × rate", ["No rate detected in column header"])
        return
    for r in rows:
        expected = r["funds"] * indirectRate
        if abs(r["indirect"] - expected) > DOLLAR_TOL:
            failures.append(
                f"Row {r['rowNum']} {r['name']}: indirect ${r['indirect']:.2f} "
                f"vs expected ${expected:.2f} (funds=${r['funds']:.2f}, rate={indirectRate})"
            )
    result.add(f"Indirect = Funds × {indirectRate:.2%}", failures)


def checkIndirectSplitConsistency(rows, result):
    """Each row's split ratio (parts/indirect) should be the same constant.

    The four split rates needn't sum to 1.0 (defaults sum to 99.3%), but the
    ratio must be uniform across rows. Inconsistent ratios mean the splits
    weren't all derived from the same indirect amount.
    """
    failures = []
    sample = next((r for r in rows if r["indirect"] != 0), None)
    if sample is None:
        result.add("Indirect splits consistent across rows", [])
        return
    expectedRatio = (sample["campus"] + sample["ovcr"]
                     + sample["coe"] + sample["dept"]) / sample["indirect"]
    for r in rows:
        if r["indirect"] == 0:
            continue
        parts = r["campus"] + r["ovcr"] + r["coe"] + r["dept"]
        ratio = parts / r["indirect"]
        if abs(ratio - expectedRatio) > 0.001:
            failures.append(
                f"Row {r['rowNum']} {r['name']}: split ratio {ratio:.4f} "
                f"vs expected {expectedRatio:.4f}"
            )
    result.add(
        f"Indirect splits consistent (each row = {expectedRatio:.2%} of indirect)",
        failures,
    )


def checkQuarterlySum(rows, result):
    """Q1+Q2+Q3+Q4 ≈ Funds per row."""
    failures = []
    for r in rows:
        if "q1" not in r:
            continue
        qSum = r["q1"] + r["q2"] + r["q3"] + r["q4"]
        if abs(qSum - r["funds"]) > DOLLAR_TOL:
            failures.append(
                f"Row {r['rowNum']} {r['name']}: Q1-Q4 sum ${qSum:.2f} "
                f"vs Funds ${r['funds']:.2f}"
            )
    result.add("Q1+Q2+Q3+Q4 = Funds", failures)


def checkTotalRow(rows, totalRow, result):
    """Total row equals sum of investigator rows for $ columns."""
    if totalRow is None:
        result.add("Total row matches sum", ["No 'Total' row found"])
        return
    failures = []
    for col in ["funds", "indirect", "campus", "ovcr", "coe", "dept"]:
        rowSum = sum(r[col] for r in rows)
        if abs(rowSum - totalRow[col]) > DOLLAR_TOL:
            failures.append(
                f"{col}: rows sum ${rowSum:.2f} vs Total ${totalRow[col]:.2f}"
            )
    result.add("Total row = sum(rows)", failures)


def checkPercentages(rows, result):
    """All Percentage values should sum to ≈ 1.0 across the whole table.

    For multi-year files each row's share is computed against the combined
    multi-year denominator, so the sum is across all rows (not per-FY).
    """
    failures = []
    s = sum(r["percentage"] for r in rows)
    if abs(s - 1.0) > PCT_TOL:
        failures.append(f"Percentages sum {s:.4f} (expected ≈ 1.0)")
    result.add("Percentage column sums to 100%", failures)


def loadSourceFyTotals(sourcePath):
    """Read a raw quarterly Excel and return per-department FY summary totals.

    For each non-skipped department section, locates the FY summary row whose
    label matches the file's fiscal year (e.g. 'FY25') and extracts the Q1-Q4
    cells (columns G-J = 7-10). These totals are entered by the source author
    and serve as ground truth for cross-checking the combined output.

    Returns (fy, {deptAbbr: {q1, q2, q3, q4, total}}).
    """
    fy, path = parseInputSpec(str(sourcePath))
    if fy is None:
        raise ValueError(f"Could not detect fiscal year from {sourcePath} "
                         "(expected filename to contain 'AY##' or 'FY##')")

    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    departments = findDepartments(ws)

    totals = {}
    for deptName, startRow, endRow in departments:
        if deptName in SKIP_DEPARTMENTS:
            continue
        # Walk the FY summary section looking for a row labeled exactly fy
        fySummaryStart = findFySummaryRow(ws, startRow, endRow)
        targetRow = None
        for r in range(fySummaryStart, endRow + 1):
            label = ws.cell(row=r, column=2).value
            if isinstance(label, str) and label.strip().upper() == fy.upper():
                targetRow = r
                break
        if targetRow is None:
            continue  # Dept exists but has no FY summary for this year
        abbr = getDeptAbbreviation(deptName)
        q = {f"q{i}": (ws.cell(row=targetRow, column=col).value or 0)
             for i, col in enumerate(QUARTER_COLUMNS.values(), start=1)}
        q["total"] = q["q1"] + q["q2"] + q["q3"] + q["q4"]
        totals[abbr] = q
    wb.close()
    return fy, totals


def checkAgainstSource(rows, sourceFiles, result):
    """Cross-check combined-file rows against per-dept FY summary rows in raw inputs.

    For each (FY, department) the sum of investigator-row q1-q4 in the combined
    output should equal the FY summary cells in the corresponding raw file
    within $1.
    """
    if not sourceFiles:
        return
    failures = []
    for src in sourceFiles:
        try:
            fy, srcTotals = loadSourceFyTotals(src)
        except Exception as e:
            failures.append(f"{src}: failed to read ({e})")
            continue

        # Sum combined rows by department for this FY
        combinedByDept = {}
        for r in rows:
            if r.get("fiscalYear") != fy and r.get("fiscalYear") is not None:
                continue
            d = r["department"]
            agg = combinedByDept.setdefault(d, {"q1": 0, "q2": 0, "q3": 0, "q4": 0})
            for k in ("q1", "q2", "q3", "q4"):
                agg[k] += r.get(k, 0) or 0

        # Compare each department in source to the combined aggregate
        for abbr, src_q in srcTotals.items():
            cmb = combinedByDept.get(abbr)
            if cmb is None:
                failures.append(f"{fy} {abbr}: missing from combined output "
                                f"(source total: ${src_q['total']:,.2f})")
                continue
            for q in ("q1", "q2", "q3", "q4"):
                if abs(cmb[q] - src_q[q]) > DOLLAR_TOL:
                    failures.append(
                        f"{fy} {abbr} {q.upper()}: combined ${cmb[q]:,.2f} "
                        f"vs source ${src_q[q]:,.2f} "
                        f"(diff ${cmb[q] - src_q[q]:+,.2f})"
                    )
        # Flag departments in combined but not in source totals
        for d in combinedByDept:
            if d not in srcTotals:
                deptTotal = sum(combinedByDept[d].values())
                if abs(deptTotal) > DOLLAR_TOL:
                    failures.append(
                        f"{fy} {d}: in combined (${deptTotal:,.2f}) "
                        f"but no FY summary row found in source"
                    )
    label = "Combined matches raw source FY summary rows"
    result.add(label, failures)


def checkGroupNames(rows, groupPath, result):
    """Every name in facultyGroups.csv should match at least one row.

    Reported as a warning, not a failure: names can be intentionally listed
    even when absent from the current dataset (e.g. group members in another
    college whose grants aren't in this combined file).
    """
    if groupPath is None or not Path(groupPath).exists():
        result.add("Group CSV name resolution",
                   [f"{groupPath} not found; skipped"], severity="warn")
        return
    groups = readFacultyGroups(groupPath)
    if not groups:
        result.add("Group CSV name resolution",
                   [f"{Path(groupPath).name} has no entries"], severity="warn")
        return
    dataNames = {r["name"] for r in rows}
    entries = [(g, n) for g, names in groups.items() for n in names]
    misses = [(g, n) for g, n in entries if n not in dataNames]
    label = (f"Group CSV name resolution "
             f"({len(entries) - len(misses)}/{len(entries)} matched, "
             f"{len(groups)} group(s))")
    messages = [f"'{n}' ({g}) has no matching row (typo or absent from dataset)"
                for g, n in misses]
    result.add(label, messages, severity="warn")


def checkAppointmentNames(rows, apptPath, result):
    """Every name in facultyAppointments.csv should match at least one row.

    A warning, like the group check: an unmatched name scales nothing in FTE
    mode, so a typo would silently leave that investigator unadjusted.
    Out-of-range percentages are already skipped (with a warning) on read.
    """
    if apptPath is None or not Path(apptPath).exists():
        result.add("Appointment CSV name resolution",
                   [f"{apptPath} not found; skipped"], severity="warn")
        return
    appointments = readFacultyAppointments(apptPath)
    if not appointments:
        result.add("Appointment CSV name resolution",
                   [f"{Path(apptPath).name} has no valid entries"], severity="warn")
        return
    dataNames = {r["name"] for r in rows}
    misses = [n for n in appointments if n not in dataNames]
    label = (f"Appointment CSV name resolution "
             f"({len(appointments) - len(misses)}/{len(appointments)} matched)")
    messages = [f"'{n}' has no matching row (typo or absent from dataset)"
                for n in misses]
    result.add(label, messages, severity="warn")


def main():
    parser = argparse.ArgumentParser(description=__doc__.split("\n")[1])
    parser.add_argument("input_file",
                        help="Combined Excel file produced by grantProcessor.py")
    parser.add_argument("--groups", default="facultyGroups.csv",
                        help="Path to facultyGroups.csv (default: facultyGroups.csv)")
    parser.add_argument("--appointments", default="facultyAppointments.csv",
                        help="Path to facultyAppointments.csv "
                             "(default: facultyAppointments.csv)")
    parser.add_argument("--source", nargs="+", default=[], metavar="RAW.xlsx",
                        help="Raw quarterly file(s) to cross-check the combined "
                             "output against (uses each file's per-department FY "
                             "summary rows as ground truth)")
    parser.add_argument("-q", "--quiet", action="store_true",
                        help="Suppress per-failure detail; show counts only")
    args = parser.parse_args()

    inputPath = Path(args.input_file)
    if not inputPath.exists():
        print(f"Error: {inputPath} not found", file=sys.stderr)
        sys.exit(2)

    print(f"Loading {inputPath.name}…")
    rows, totalRow, rate, hasFy, hasQuarters = loadCombined(inputPath)
    print(f"  {len(rows)} investigator rows, "
          f"{'multi-year' if hasFy else 'single-year'}, "
          f"{'with quarters' if hasQuarters else 'no quarters'}, "
          f"indirect rate {rate:.2%}" if rate else "indirect rate unknown")

    result = CheckResult()
    checkIndirectFormula(rows, rate, result)
    checkIndirectSplitConsistency(rows, result)
    if hasQuarters:
        checkQuarterlySum(rows, result)
    checkTotalRow(rows, totalRow, result)
    checkPercentages(rows, result)
    if args.source:
        checkAgainstSource(rows, args.source, result)
    checkGroupNames(rows, args.groups, result)
    checkAppointmentNames(rows, args.appointments, result)

    result.report(verbose=not args.quiet)

    _, _, fails, _ = result.summary()
    sys.exit(0 if fails == 0 else 1)


if __name__ == "__main__":
    main()
