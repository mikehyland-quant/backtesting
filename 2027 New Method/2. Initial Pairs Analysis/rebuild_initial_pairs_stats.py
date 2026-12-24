#!/usr/bin/env python3
"""Rebuild AAA_Stats_InitialPairs.xlsx from the active InitialPairs workbooks.

Run from "2. Initial Pairs Analysis":
    python rebuild_initial_pairs_stats.py
    python rebuild_initial_pairs_stats.py --dry-run
Requires openpyxl (pip install openpyxl). Close the AAA workbook in Excel first.
"""
from __future__ import annotations

import argparse
import math
import os
import re
import shutil
import sys
import tempfile
from collections import Counter
from copy import copy, deepcopy
from datetime import datetime
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.worksheet.filters import AutoFilter, SortCondition, SortState
from openpyxl.worksheet.table import TableColumn

MASTER_NAME = "AAA_Stats_InitialPairs.xlsx"
SOURCE_NAME = re.compile(r"^(.+?)_InitialPairs(?:\s*\(\d+\))*\.xlsx$", re.I)
AGGREGATE_LABELS = {"average", "best", "worst"}
METRICS = {
    "Correlation": ("Correlation",),
    "Cointegration": ("Cointegration",),
    "Pkg Rtn Vol": ("Volatility", "Pkg Rtn Vol"),
}
# Order and labels are taken from the actual master worksheet headers.
PERIOD_COLUMNS = (
    "2017–2026", "Full_History", "Recent_5Y", "Recent_3Y", "Recent_2Y",
    "Recent_1Y", "Historical_2018_2020", "Historical_2021_2023",
    "Historical_2024_2026", "Average", "Best", "Worst",
)
OUTPUT_COLUMNS = ("Group", "Pair", "Observations (full sample)", *PERIOD_COLUMNS)
NS = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
R_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def key(value):
    """Treat spaces, dashes, underscores and capitalization in labels alike."""
    return re.sub(r"[^a-z0-9]+", "", str(value or "").casefold())


def fail(message):
    raise ValueError(message)


def check_sheet_ids(path, check_zip=False):
    """Excel requires distinct internal sheet identifiers, independently of names."""
    with ZipFile(path) as z:
        if check_zip and z.testzip() is not None:
            fail(f"{path}: corrupt ZIP part")
        sheets = ET.fromstring(z.read("xl/workbook.xml")).findall("x:sheets/x:sheet", NS)
        ids = [s.get("sheetId") for s in sheets]
        rids = [s.get(R_ID) for s in sheets]
        if (not sheets or None in ids or None in rids
                or len(set(ids)) != len(ids) or len(set(rids)) != len(rids)):
            fail(f"{path}: missing or duplicate worksheet IDs; repair this file in Excel first.")


def discover(root):
    result = []
    for parent, dirs, files in os.walk(root):
        # Skip archived items and temporary files; do not follow symlink directories.
        dirs[:] = sorted(d for d in dirs if d.casefold() != "xold"
                          and not d.startswith("."))
        for name in sorted(files):
            if name.startswith("~$") or name.casefold().startswith("aaa_"):
                continue
            match = SOURCE_NAME.fullmatch(name)
            if match:
                result.append((match.group(1), Path(parent) / name))
    result.sort(key=lambda p: (p[0].casefold(), str(p[1]).casefold()))
    if not result:
        fail(f"No *_InitialPairs.xlsx files found under {root}")
    by_group = {}
    for group, path in result:
        if group.casefold() in by_group:
            fail(f"Two active files for group {group}:\n"
                 f"  {by_group[group.casefold()]}\n  {path}\n"
                 "Move the obsolete file into xOld, then rerun.")
        by_group[group.casefold()] = path
    return result


def worksheet(workbook, aliases):
    by_name = {key(name): name for name in workbook.sheetnames}
    for alias in aliases:
        if key(alias) in by_name:
            return workbook[by_name[key(alias)]]
    fail(f"Missing worksheet: {' / '.join(aliases)}")


def read_header(ws, required):
    rows = iter(ws.iter_rows(values_only=True))
    try:
        headers = next(rows)
    except StopIteration:
        fail(f"{ws.title}: empty worksheet")
    lookup = {}
    for i, value in enumerate(headers):
        normalized = key(value)
        if not normalized:
            continue
        if normalized in lookup:
            fail(f"{ws.title}: duplicate column header {value!r}")
        lookup[normalized] = i
    missing = [h for h in required if key(h) not in lookup]
    if missing:
        fail(f"{ws.title}: missing column(s): {', '.join(missing)}")
    return rows, [lookup[key(h)] for h in required]


def field(row, index):
    return row[index] if index < len(row) else None


def number(value, location, integer=False):
    if value is None or value == "":
        if integer:
            fail(f"{location}: missing observation count")
        return None
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
        fail(f"{location}: expected a numeric value or blank, got {value!r}")
    if integer:
        if value < 0 or int(value) != value:
            fail(f"{location}: invalid observation count {value!r}")
        return int(value)
    return value


def read_source(path, group):
    """Return exact source statistics, with distinct price and return sample counts."""
    check_sheet_ids(path)
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        summary = worksheet(wb, ("Pair Summary",))
        rows, cols = read_header(summary, (
            "Pair", "Sym1", "Sym2", "Period", "Common prices", "Common returns"))
        obs = {}
        all_pairs = set()
        for row in rows:
            pair, sym1, sym2, period, prices, returns = (field(row, c) for c in cols)
            if pair is None or pair == "":
                continue
            if not isinstance(pair, str):
                fail(f"Pair Summary: invalid pair name {pair!r}")
            all_pairs.add(pair)
            if key(period) != key(PERIOD_COLUMNS[0]):
                continue
            if pair in obs:
                fail(f"Pair Summary: duplicate 2017–2026 row for {pair}")
            p = number(prices, f"{pair} common prices", integer=True)
            r = number(returns, f"{pair} common returns", integer=True)
            if r > p:
                fail(f"{pair}: return observations exceed price observations")
            if not (isinstance(sym1, str) and isinstance(sym2, str) and sym1.strip() and sym2.strip()):
                fail(f"{pair}: missing Sym1 or Sym2")
            obs[pair] = (p, r, tuple(sorted((sym1.strip().casefold(), sym2.strip().casefold()))))
        if not obs or set(obs) != all_pairs:
            fail(f"Pair Summary: missing full-sample row(s) for {sorted(all_pairs - set(obs))}")
        result = {}
        for output_tab, aliases in METRICS.items():
            ws = worksheet(wb, aliases)
            rows, cols = read_header(ws, ("Pair", *PERIOD_COLUMNS))
            by_pair = {}
            for row in rows:
                pair = field(row, cols[0])
                if pair is None or pair == "" or str(pair).strip().casefold() in AGGREGATE_LABELS:
                    continue
                if pair not in obs:
                    fail(f"{ws.title}: {pair!r} not present in Pair Summary")
                if pair in by_pair:
                    fail(f"{ws.title}: duplicate pair {pair}")
                vals = tuple(number(field(row, c), f"{ws.title}, {pair}, {h}")
                             for h, c in zip(PERIOD_COLUMNS, cols[1:]))
                count = obs[pair][0 if output_tab == "Cointegration" else 1]
                by_pair[pair] = (group, pair, count, *vals)
            if set(by_pair) != set(obs):
                fail(f"{ws.title}: missing pair(s) {sorted(set(obs) - set(by_pair))}")
            result[output_tab] = list(by_pair.values())
        return result, obs
    except Exception as exc:
        fail(f"{path}: {exc}")
    finally:
        wb.close()


def gather(sources, root, allow_duplicates):
    output = {tab: [] for tab in METRICS}
    inventory = []
    seen = {}
    for group, path in sources:
        stats, obs = read_source(path, group)
        for pair, (_prices, _returns, legs) in obs.items():
            if legs in seen:
                message = f"Duplicate ETF/symbol combination: {seen[legs]} AND {path.relative_to(root)}: {pair}"
                if not allow_duplicates:
                    fail(message + "\nMove any obsolete input to xOld, or use --allow-duplicate-pairs if intentional.")
                print("WARNING:", message)
            seen[legs] = f"{path.relative_to(root)}: {pair}"
        for tab in METRICS:
            output[tab].extend(stats[tab])
        inventory.append((path.name, group, len(obs)))
        print(f"{str(path.relative_to(root)):<66} {len(obs):>4} pairs")

    # Sort the three sheets independently by Average (column M).
    # Blank averages sort after numeric ones; group and pair break ties.
    for tab, rows in output.items():
        def sort_key(row):
            avg = row[12]
            return (avg is None,
                    0 if avg is None else -avg if tab == "Correlation" else avg,
                    row[0].casefold(), row[1].casefold())
        rows.sort(key=sort_key)
    inventory.sort(key=lambda r: (r[0].casefold(), r[1].casefold()))
    return output, inventory


def replace_rows(ws, rows, expected_headers):
    actual_headers = tuple(ws.cell(1, c).value for c in range(1, len(expected_headers) + 1))
    if tuple(map(key, actual_headers)) != tuple(map(key, expected_headers)):
        fail(f"Template {ws.title}: unexpected headers {actual_headers!r}")
    row_styles = [copy(ws.cell(2, c)._style) for c in range(1, len(expected_headers) + 1)]
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)
    for i in list(ws.row_dimensions):
        if i > 1:
            del ws.row_dimensions[i]
    for r, values in enumerate(rows, start=2):
        for c, value in enumerate(values, start=1):
            cell = ws.cell(r, c, value)
            cell._style = copy(row_styles[c - 1])
    return actual_headers


def update_metric_table(ws, headers, end_row, descending):
    if len(ws.tables) != 1:
        fail(f"Template {ws.title}: expected exactly one Excel table")
    table = next(iter(ws.tables.values()))
    old_columns = {key(c.name): c for c in table.tableColumns}

    # The supplied template's Excel tables still have 14 columns even though
    # their visible headers have 15. Rebuild table columns to match the sheet.
    new_columns = []
    for i, header in enumerate(headers, start=1):
        original = old_columns.get(key(header))
        if original is None and key(header) == key("Recent_5Y"):
            original = old_columns.get(key("Recent_3Y"))
        column = deepcopy(original) if original else TableColumn(id=i, name=header)
        column.id = i
        column.name = header
        new_columns.append(column)

    table.ref = f"A1:O{end_row}"
    table.tableColumns = new_columns
    # Clear old filters, and retain the intended Average sort in the table.
    table.autoFilter = AutoFilter(ref=table.ref)
    table.sortState = SortState(ref=f"A2:O{end_row}", sortCondition=[
        SortCondition(ref=f"M2:M{end_row}", descending=descending)])
    ws.auto_filter.ref = None

    # Extend the template's existing Average color scale to all new rows.
    existing = list(ws.conditional_formatting)
    rules = [deepcopy(rule) for cf in existing for rule in ws.conditional_formatting[cf]]
    if len(rules) != 1 or rules[0].type != "colorScale":
        fail(f"Template {ws.title}: expected exactly one conditional color-scale rule")
    for cf in existing:
        del ws.conditional_formatting[str(cf.sqref)]
    ws.conditional_formatting.add(f"M2:M{end_row}", rules[0])


def same(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return math.isclose(a, b, rel_tol=1e-12, abs_tol=1e-15)
    return a == b


def verify_output(path, expected, inventory):
    check_sheet_ids(path, check_zip=True)
    wb = load_workbook(path, data_only=True)
    try:
        for tab, rows in {**expected, "Source Files": inventory}.items():
            ws = wb[tab]
            actual = list(ws.values)[1:]
            if len(actual) != len(rows):
                fail(f"Output {tab}: expected {len(rows)} rows, got {len(actual)}")
            for line, (wanted, got) in enumerate(zip(rows, actual), 2):
                if len(wanted) != len(got) or not all(same(a, b) for a, b in zip(wanted, got)):
                    fail(f"Output {tab}: saved value mismatch on row {line}")
            if tab in METRICS:
                t = next(iter(ws.tables.values()))
                last = len(rows) + 1
                if t.ref != f"A1:O{last}" or len(t.tableColumns) != 15:
                    fail(f"Output {tab}: incorrectly sized Excel table")
                if tuple(c.name for c in t.tableColumns) != tuple(c.value for c in ws[1]):
                    fail(f"Output {tab}: table header mismatch")
                if t.autoFilter.ref != t.ref:
                    fail(f"Output {tab}: incorrectly sized filter range")
                if [str(cf.sqref) for cf in ws.conditional_formatting] != [f"M2:M{last}"]:
                    fail(f"Output {tab}: incorrect conditional-format range")
    finally:
        wb.close()


def build(master, root, stats, inventory):
    wb = load_workbook(master)
    tmp = None
    try:
        if wb.sheetnames != [*METRICS, "Source Files"]:
            fail(f"Unexpected master workbook sheets: {wb.sheetnames}")
        for tab, rows in stats.items():
            ws = wb[tab]
            headers = replace_rows(ws, rows, OUTPUT_COLUMNS)
            update_metric_table(ws, headers, len(rows) + 1, tab == "Correlation")
        replace_rows(wb["Source Files"], inventory, ("File name", "Group", "Pairs"))

        # Validate a temporary file before touching the existing master.
        with tempfile.NamedTemporaryFile(prefix=".AAA_stats_", suffix=".xlsx",
                                         dir=root, delete=False) as file:
            tmp = Path(file.name)
        wb.save(tmp)
        wb.close()
        verify_output(tmp, stats, inventory)

        archive = root / "xOld"
        archive.mkdir(exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        backup = archive / f"AAA_Stats_InitialPairs_before_{timestamp}.xlsx"
        shutil.copy2(master, backup)
        os.replace(tmp, master)  # atomic on the same drive, if Excel has closed master
        tmp = None
        print(f"\nVerified and updated: {master}")
        print(f"Previous version backed up to: {backup}")
    finally:
        wb.close()
        if tmp is not None:
            tmp.unlink(missing_ok=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--root", type=Path, default=Path.cwd(),
                        help="Initial Pairs Analysis folder (default: current directory)")
    parser.add_argument("--dry-run", action="store_true", help="Validate and count sources without changing the master")
    parser.add_argument("--allow-duplicate-pairs", action="store_true",
                        help="Include an identical unordered pair in different groups, if intentional")
    args = parser.parse_args()
    root = args.root.expanduser().resolve()
    master = root / MASTER_NAME
    if not master.is_file():
        fail(f"Template not found: {master}\nRun from the Initial Pairs Analysis folder, or use --root.")
    sources = discover(root)
    stats, inventory = gather(sources, root, args.allow_duplicate_pairs)
    total = sum(r[2] for r in inventory)
    if any(len(rows) != total for rows in stats.values()):
        fail("Inconsistent pair counts across statistical sheets")
    print(f"\nTotal: {len(inventory)} source workbooks, {total} pairs.")
    if args.dry_run:
        print("Dry run only; no files changed.")
    else:
        build(master, root, stats, inventory)


if __name__ == "__main__":
    try:
        main()
    except (OSError, ValueError, KeyError) as exc:
        print(f"\nERROR: {exc}", file=sys.stderr)
        print("Master not replaced unless a verified replacement completed.", file=sys.stderr)
        sys.exit(1)
