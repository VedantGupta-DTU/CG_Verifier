#!/usr/bin/env python3
"""
CG Verifier — verify 'Aggregate CGPA' entries in an Excel sheet against
official results published on resulthubdtu.com.

Usage:
    python3 verify_cgpa.py input.xlsx [-o output.xlsx] [--refresh]

The input sheet must contain the columns 'Roll No' and 'Aggregate CGPA'.
The output sheet is a copy of the input with a 'Verified_Aggregate_CGPA'
column inserted immediately after 'Aggregate CGPA', and each data row
color-coded:

    green  — sheet CGPA exactly matches the website
    yellow — difference > 0 and < 0.05 (rounding-level discrepancy)
    red    — difference >= 0.05 (major mismatch / bad sheet value)
    gray   — roll number not found on the website (NOT FOUND)
"""

import argparse
import copy
import json
import os
import re
import sys
import time
from pathlib import Path

import requests
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

BASE_URL = "https://www.resulthubdtu.com/DTU/Results/{year}"
# Vercel (and most serverless platforms) ship a read-only filesystem except
# for /tmp, which is writable but ephemeral per container. Use it there;
# use a local .cache/ next to this file for normal CLI/dev use otherwise.
CACHE_DIR = (Path("/tmp/cg_verifier_cache") if os.environ.get("VERCEL")
            else Path(__file__).resolve().parent / ".cache")
CACHE_MAX_AGE_SECONDS = 24 * 3600
YEARS_OF_COURSE = 4  # admission year 20XX -> batch page 20XX + 4

FILL_GREEN = PatternFill("solid", fgColor="C6EFCE")
FILL_YELLOW = PatternFill("solid", fgColor="FFEB9C")
FILL_RED = PatternFill("solid", fgColor="FFC7CE")
FILL_GRAY = PatternFill("solid", fgColor="D9D9D9")
FILL_HEADER = PatternFill("solid", fgColor="4472C4")

MAJOR_DIFF = 0.05
EXACT_EPS = 1e-9


# --------------------------------------------------------------------------
# Roll number handling
# --------------------------------------------------------------------------

def normalize_roll(raw):
    """Normalize a roll number to a canonical key like ('23', 'CS', 275).

    Accepts variations such as '23/CS/275', '2K23/CS/275', '23\\CS\\275',
    '23-cs-060', ' 23 / CS / 60 '. Returns None if unparseable.
    """
    if raw is None:
        return None
    s = str(raw).strip().upper()
    s = s.replace("\\", "/").replace("-", "/").replace(" ", "")
    s = re.sub(r"^2K(\d{2})", r"\1", s)  # 2K23/... -> 23/...
    m = re.match(r"^(\d{2})/([A-Z]{2,4})/(\d{1,4})$", s)
    if not m:
        return None
    year, branch, num = m.groups()
    return (year, branch, int(num))


def batch_year_for_roll(roll_key):
    """Map an admission-year prefix ('23') to the site's batch page (2027)."""
    return 2000 + int(roll_key[0]) + YEARS_OF_COURSE


# --------------------------------------------------------------------------
# Website fetching / parsing
# --------------------------------------------------------------------------

def fetch_batch_html(year, refresh=False, log=print):
    """Fetch the results page HTML for a batch year, with a best-effort cache.

    Caching is a pure optimization: if the filesystem isn't writable (e.g. a
    cold Vercel container before /tmp gets sized, or a read-only mount) the
    fetch still succeeds, it's just uncached.
    """
    cache_file = CACHE_DIR / f"results_{year}.html"
    if not refresh:
        try:
            if cache_file.exists():
                age = time.time() - cache_file.stat().st_mtime
                if age < CACHE_MAX_AGE_SECONDS:
                    log(f"  [cache] using cached page for batch {year} "
                        f"({age / 60:.0f} min old; --refresh to refetch)")
                    return cache_file.read_text(encoding="utf-8")
        except OSError:
            pass

    url = BASE_URL.format(year=year)
    log(f"  [fetch] {url}")
    resp = requests.get(
        url,
        timeout=60,
        headers={"User-Agent": "Mozilla/5.0 (CG-Verifier)"},
    )
    resp.raise_for_status()
    try:
        CACHE_DIR.mkdir(parents=True, exist_ok=True)
        cache_file.write_text(resp.text, encoding="utf-8")
    except OSError:
        pass
    return resp.text


# Student records are embedded in the page's React flight payload as
# escaped JSON objects: {\"Name\":\"...\",\"Roll_No\":\"23/CS/275\",...}
STUDENT_RE = re.compile(
    r'\{"Name":"(?:[^"\\]|\\.)*","Roll_No":"(?:[^"\\]|\\.)*".*?\}'
)


def parse_students(html):
    """Extract {roll_key: {name, cgpa}} from the results page HTML."""
    unescaped = html.replace('\\"', '"')
    students = {}
    for m in STUDENT_RE.finditer(unescaped):
        try:
            rec = json.loads(m.group(0))
        except json.JSONDecodeError:
            continue
        key = normalize_roll(rec.get("Roll_No"))
        if key is None:
            continue
        try:
            cgpa = float(rec.get("CUMULATIVE_GPA"))
        except (TypeError, ValueError):
            continue
        students[key] = {"name": rec.get("Name", ""), "cgpa": cgpa}
    return students


# --------------------------------------------------------------------------
# Excel processing
# --------------------------------------------------------------------------

def find_header(ws, max_scan=15):
    """Locate the header row and the 'Roll No' / 'Aggregate CGPA' columns."""
    for row in ws.iter_rows(min_row=1, max_row=max_scan):
        names = {}
        for cell in row:
            if cell.value is None:
                continue
            names[str(cell.value).strip().lower()] = cell.column
        if "roll no" in names and "aggregate cgpa" in names:
            return row[0].row, names["roll no"], names["aggregate cgpa"]
    raise ValueError(
        "Could not find a header row containing both "
        "'Roll No' and 'Aggregate CGPA' in the first "
        f"{max_scan} rows of the sheet.")


def classify(sheet_cgpa, site_cgpa, cutoff=None):
    """Return (status, fill) for a sheet value vs the website value.

    If `cutoff` is given and the verified (website) CGPA is below it, the row
    is forced red with status 'below_cutoff' — this takes precedence over the
    match-based statuses, but not over 'not_found' (which has no CGPA to test).
    """
    if site_cgpa is None:
        return "not_found", FILL_GRAY
    if cutoff is not None and site_cgpa < cutoff:
        return "below_cutoff", FILL_RED
    try:
        sheet_val = float(sheet_cgpa)
    except (TypeError, ValueError):
        return "major", FILL_RED  # missing/non-numeric sheet value
    # Round to avoid float artifacts at the 0.05 boundary
    # (e.g. 4.819 - 4.769 -> 0.049999999999999822).
    diff = round(abs(sheet_val - site_cgpa), 6)
    if diff < EXACT_EPS:
        return "exact", FILL_GREEN
    if diff < MAJOR_DIFF:
        return "minor", FILL_YELLOW
    return "major", FILL_RED


def verify_workbook(wb, refresh=False, cutoff=None, log=print):
    """Verify an in-memory workbook in place and return a summary dict.

    Mutates `wb`: inserts the 'Verified_Aggregate_CGPA' column and color-codes
    each data row. Returns a dict with counts, per-row results, and metadata.
    If `cutoff` is given, any row whose verified CGPA is below it is forced red
    ('below_cutoff'). Raises ValueError if the sheet is missing required
    columns / rows.
    """
    ws = wb.active

    header_row, roll_col, cgpa_col = find_header(ws)
    log(f"Sheet '{ws.title}': header on row {header_row}, "
        f"'Roll No' in column {roll_col}, 'Aggregate CGPA' in column {cgpa_col}")

    # Collect rows and the batch years we need.
    rows = []  # (row_idx, roll_key, raw_roll)
    years = set()
    for row_idx in range(header_row + 1, ws.max_row + 1):
        raw_roll = ws.cell(row=row_idx, column=roll_col).value
        if raw_roll is None or str(raw_roll).strip() == "":
            continue
        key = normalize_roll(raw_roll)
        rows.append((row_idx, key, raw_roll))
        if key:
            years.add(batch_year_for_roll(key))

    if not rows:
        raise ValueError("No data rows with a roll number were found under "
                         "the 'Roll No' column.")
    log(f"{len(rows)} rows to verify; batch year(s) detected: "
        f"{sorted(years) or 'none'}")

    # Fetch and parse each needed batch page.
    site = {}
    fetch_errors = []
    for year in sorted(years):
        try:
            html = fetch_batch_html(year, refresh=refresh, log=log)
        except requests.RequestException as exc:
            log(f"  WARNING: could not fetch batch {year} ({exc}); "
                f"its rows will be marked NOT FOUND")
            fetch_errors.append(year)
            continue
        found = parse_students(html)
        log(f"  parsed {len(found)} student records for batch {year}")
        site.update(found)

    # Insert the verified column right after 'Aggregate CGPA'.
    verified_col = cgpa_col + 1
    ws.insert_cols(verified_col)
    header_cell = ws.cell(row=header_row, column=verified_col,
                          value="Verified_Aggregate_CGPA")
    src_header = ws.cell(row=header_row, column=cgpa_col)
    header_cell.font = Font(bold=True, color="FFFFFF")
    header_cell.fill = FILL_HEADER
    if src_header.border:
        header_cell.border = copy.copy(src_header.border)
    letter = header_cell.column_letter
    ws.column_dimensions[letter].width = max(
        ws.column_dimensions[letter].width or 0, len(header_cell.value) + 2)

    # Verify each row and color it.
    counts = {"exact": 0, "minor": 0, "major": 0,
              "below_cutoff": 0, "not_found": 0}
    results = []
    last_col = ws.max_column
    for row_idx, key, raw_roll in rows:
        rec = site.get(key)
        site_cgpa = rec["cgpa"] if rec else None
        sheet_cgpa = ws.cell(row=row_idx, column=cgpa_col).value

        out_cell = ws.cell(row=row_idx, column=verified_col)
        out_cell.value = site_cgpa if site_cgpa is not None else "NOT FOUND"

        status, fill = classify(sheet_cgpa, site_cgpa, cutoff=cutoff)
        counts[status] += 1
        for col in range(1, last_col + 1):
            ws.cell(row=row_idx, column=col).fill = fill

        diff = None
        if site_cgpa is not None and isinstance(sheet_cgpa, (int, float)):
            diff = round(abs(float(sheet_cgpa) - site_cgpa), 3)
        results.append({
            "roll": str(raw_roll),
            "name": rec["name"] if rec else "",
            "sheet": sheet_cgpa,
            "site": site_cgpa,
            "diff": diff,
            "status": status,
        })

    return {
        "counts": counts,
        "total": len(rows),
        "results": results,
        "years": sorted(years),
        "fetch_errors": fetch_errors,
        "cutoff": cutoff,
    }


def _print_summary(summary):
    counts = summary["counts"]
    cutoff = summary.get("cutoff")
    print("\n===== VERIFICATION SUMMARY =====")
    print(f"  exact match  (green) : {counts['exact']}")
    print(f"  minor diff   (yellow): {counts['minor']}  (0 < diff < {MAJOR_DIFF})")
    print(f"  major diff   (red)   : {counts['major']}  (diff >= {MAJOR_DIFF})")
    if cutoff is not None:
        print(f"  below cutoff (red)   : {counts['below_cutoff']}  "
              f"(verified CGPA < {cutoff})")
    print(f"  not found    (gray)  : {counts['not_found']}")
    flagged = [r for r in summary["results"] if r["status"] != "exact"]
    if flagged:
        print("\n  Flagged rows:")
        for r in flagged:
            site_s = r["site"] if r["site"] is not None else "—"
            print(f"    {r['roll']:<15} sheet={r['sheet']!s:<8} "
                  f"site={site_s!s:<8} [{r['status'].upper()}]")


def process(input_path, output_path, refresh=False, cutoff=None):
    wb = load_workbook(input_path)
    try:
        summary = verify_workbook(wb, refresh=refresh, cutoff=cutoff)
    except ValueError as exc:
        sys.exit(f"ERROR: {exc}")
    wb.save(output_path)
    _print_summary(summary)
    print(f"\nSaved: {output_path}")


def main():
    ap = argparse.ArgumentParser(
        description="Verify 'Aggregate CGPA' in an Excel sheet against "
                    "resulthubdtu.com results.")
    ap.add_argument("input", help="input .xlsx file with "
                                  "'Roll No' and 'Aggregate CGPA' columns")
    ap.add_argument("-o", "--output",
                    help="output .xlsx path (default: <input>_verified.xlsx)")
    ap.add_argument("--refresh", action="store_true",
                    help="ignore the local cache and refetch the website")
    ap.add_argument("--cutoff", type=float, default=None,
                    help="CGPA cutoff; rows whose verified CGPA is below this "
                         "are forced red (e.g. --cutoff 7.5)")
    args = ap.parse_args()

    input_path = Path(args.input)
    if not input_path.exists():
        sys.exit(f"ERROR: input file not found: {input_path}")
    output_path = Path(args.output) if args.output else \
        input_path.with_name(input_path.stem + "_verified.xlsx")

    process(input_path, output_path, refresh=args.refresh, cutoff=args.cutoff)


if __name__ == "__main__":
    main()
