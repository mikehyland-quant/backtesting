"""Alphabetize symbol columns and worksheet tabs in CleanData workbooks.

Windows + installed desktop Excel + pywin32 required.
Dry run by default. Pass --apply to save changes, with original-file backups.
"""
from __future__ import annotations

import argparse
from datetime import datetime
from pathlib import Path
import shutil
import sys

DEFAULT_FOLDER = Path(
    r"C:\Users\micha\git-projects\backtesting\2027 New Method\1. Clean Data"
)
XL_TO_LEFT = -4159
XL_SHIFT_TO_RIGHT = -4161
EXTENSIONS = {".xlsx", ".xlsm", ".xlsb", ".xls"}


def eligible(path):
    return (
        path.is_file()
        and path.suffix.lower() in EXTENSIONS
        and not path.name.startswith("~$")
        and not path.stem.casefold().startswith("aaa_cleandata_template")
    )


def sheet_names(wb):
    return [str(wb.Sheets.Item(i).Name) for i in range(1, wb.Sheets.Count + 1)]


def desired_tab_order(names, symbols):
    """Sort only symbol slots, keeping every other sheet at its original index."""
    symbol_set = {s.casefold() for s in symbols}
    ordered = iter(sorted(
        (name for name in names if name.casefold() in symbol_set),
        key=str.casefold,
    ))
    return [next(ordered) if n.casefold() in symbol_set else n for n in names]


def plan(wb):
    names = sheet_names(wb)
    worksheet_names = {
        str(wb.Worksheets.Item(i).Name).casefold(): str(wb.Worksheets.Item(i).Name)
        for i in range(1, wb.Worksheets.Count + 1)
    }
    if "validations" not in worksheet_names:
        raise ValueError("No Validations worksheet.")
    ws = wb.Worksheets.Item(worksheet_names["validations"])
    if str(ws.Cells.Item(1, 1).Value2).strip().casefold() != "symbol":
        raise ValueError("Expected Symbol in Validations!A1.")
    last_col = int(ws.Cells.Item(1, ws.Columns.Count).End(XL_TO_LEFT).Column)
    if last_col < 2:
        raise ValueError("No symbol headers on Validations.")
    headers = [
        ws.Cells.Item(1, c).Value2 for c in range(2, last_col + 1)
    ]
    if any(not isinstance(h, str) or not h.strip() for h in headers):
        raise ValueError("Blank or non-text header inside the symbol block.")
    if len({h.casefold() for h in headers}) != len(headers):
        raise ValueError("Duplicate symbol headers.")
    if any(h.casefold() not in worksheet_names or h.casefold() == "validations"
           for h in headers):
        raise ValueError("At least one validation header has no matching symbol tab.")
    if any(ws.Cells.Item(1, c).HasFormula or ws.Cells.Item(1, c).MergeCells
           for c in range(2, last_col + 1)):
        raise ValueError("Calculated or merged symbol headers: manual review needed.")
    target_headers = sorted(headers, key=str.casefold)
    target_tabs = desired_tab_order(names, headers)
    return ws, headers, target_headers, names, target_tabs


def column_snapshot(ws, headers, last_row):
    """Record constants, formula locations, formats and column settings by symbol.

    Excel may legitimately rewrite formula addresses when moving columns.
    We therefore verify the location of every formula rather than demand identical
    formula text. No values or formulas are written by this function.
    """
    out = {}
    for col, sym in enumerate(headers, 2):
        cell_data = []
        for row in range(1, last_row + 1):
            cell = ws.Cells.Item(row, col)
            is_formula = bool(cell.HasFormula)
            style = cell.Style
            # Range.Style can be either a string or an Excel Style COM object.
            style_name = style if isinstance(style, str) else str(style.Name)
            cell_data.append((
                is_formula,
                None if is_formula else cell.Value2,
                cell.NumberFormat,
                style_name,
            ))
        entire = ws.Columns.Item(col)
        out[sym] = {
            "cells": tuple(cell_data),
            "width": entire.ColumnWidth,
            "hidden": bool(entire.Hidden),
        }
    return out


def rearrange(excel, wb, ws, headers, target_headers, old_tabs, target_tabs):
    if wb.ProtectStructure or ws.ProtectContents:
        raise ValueError("Workbook structure or Validations sheet is protected.")

    last_row = int(ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1)
    before = None
    if headers != target_headers:
        before = column_snapshot(ws, headers, last_row)
        current = list(headers)
        # Only move from right to left; the already sorted prefix stays intact.
        for i, sym in enumerate(target_headers):
            j = current.index(sym)
            if j == i:
                continue
            ws.Columns.Item(j + 2).Cut()
            ws.Columns.Item(i + 2).Insert(XL_SHIFT_TO_RIGHT)
            excel.CutCopyMode = False
            current.insert(i, current.pop(j))

        # Excel's Insert Cut Cells can retain destination widths in some cases.
        # Restore each symbol's original column properties if necessary.
        for col, sym in enumerate(target_headers, 2):
            full = ws.Columns.Item(col)
            info = before[sym]
            if info["width"] is not None and full.ColumnWidth != info["width"]:
                full.ColumnWidth = info["width"]
            if bool(full.Hidden) != info["hidden"]:
                full.Hidden = info["hidden"]

        after = column_snapshot(ws, target_headers, last_row)
        if before != after:
            raise RuntimeError(
                "Validation constants, formula locations, number formats, styles "
                "or column properties changed unexpectedly. Workbook will not be saved."
            )

    if old_tabs != target_tabs:
        # Arrange the full desired order, keeping non-symbol tabs in the same slots.
        for i, name in enumerate(target_tabs, 1):
            current = str(wb.Sheets.Item(i).Name)
            if current != name:
                wb.Sheets.Item(name).Move(wb.Sheets.Item(i))

    actual_headers = [
        ws.Cells.Item(1, c).Value2 for c in range(2, len(target_headers) + 2)
    ]
    if actual_headers != target_headers or sheet_names(wb) != target_tabs:
        raise RuntimeError("Final ordering verification failed. Not saving.")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--folder", type=Path, default=DEFAULT_FOLDER,
                        help="Clean Data folder (defaults to the project's Windows path).")
    parser.add_argument("--apply", action="store_true",
                        help="Actually reorder and save workbooks. Default is a dry run.")
    args = parser.parse_args()
    folder = args.folder.expanduser().resolve()
    if not folder.is_dir():
        parser.error(f"Folder not found: {folder}")
    files = sorted((p for p in folder.iterdir() if eligible(p)),
                   key=lambda p: p.name.casefold())
    if not files:
        print("No eligible Excel files found.")
        return 0

    try:
        import pythoncom
        from win32com.client import DispatchEx
    except ImportError:
        print("Install pywin32 first: python -m pip install pywin32", file=sys.stderr)
        return 1

    backup_dir = folder / (
        "_Sort_Backup_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    )
    print(f"{'APPLY' if args.apply else 'DRY RUN'}: {folder}")
    print(f"{len(files)} eligible workbook(s).")
    pythoncom.CoInitialize()
    excel = None
    counts = {"changed": 0, "would change": 0, "already sorted": 0, "skipped": 0}
    try:
        # Dedicated Excel instance, not any existing user session.
        excel = DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.ScreenUpdating = False
        excel.AutomationSecurity = 3  # Force-disable macros.
        excel.AskToUpdateLinks = False
        for path in files:
            wb = None
            print(f"\n{path.name}")
            try:
                # Do not update external links or open read-write during a dry run.
                wb = excel.Workbooks.Open(
                    str(path), UpdateLinks=0, ReadOnly=not args.apply,
                    IgnoreReadOnlyRecommended=True, AddToMru=False,
                )
                ws, headers, target_headers, names, target_tabs = plan(wb)
                columns_change = headers != target_headers
                tabs_change = names != target_tabs
                if not columns_change and not tabs_change:
                    print("  Already sorted; no save.")
                    counts["already sorted"] += 1
                    continue
                if columns_change:
                    print("  Validation columns: " + ", ".join(headers))
                    print("                   -> " + ", ".join(target_headers))
                else:
                    print("  Validation columns already sorted.")
                if tabs_change:
                    print("  Worksheet tabs: " + ", ".join(target_tabs))
                else:
                    print("  Worksheet tabs already sorted.")
                if not args.apply:
                    counts["would change"] += 1
                    continue
                if wb.ReadOnly:
                    raise ValueError("Workbook is read-only or open elsewhere.")

                # Make a byte-for-byte backup of the original before any edits.
                backup_dir.mkdir(exist_ok=True)
                shutil.copy2(path, backup_dir / path.name)
                active_name = str(wb.ActiveSheet.Name)
                rearrange(excel, wb, ws, headers, target_headers, names, target_tabs)
                # Sheet.Move can change the active sheet; restore it.
                wb.Sheets.Item(active_name).Activate()
                wb.Save()
                counts["changed"] += 1
                print("  Saved; original backed up.")
            except Exception as exc:
                counts["skipped"] += 1
                print(f"  SKIPPED/ERROR: {exc}")
            finally:
                excel.CutCopyMode = False
                if wb is not None:
                    # Any unsaved changes, including a failed reorder, are discarded.
                    wb.Close(SaveChanges=False)
    finally:
        if excel is not None:
            excel.Quit()
        pythoncom.CoUninitialize()

    print("\nSummary:")
    for label, count in counts.items():
        print(f"  {label}: {count}")
    if backup_dir.exists():
        print(f"  Original backups: {backup_dir}")
    if not args.apply:
        print("  Dry run: no workbooks were saved. Rerun with --apply to commit.")
    return 1 if counts["skipped"] else 0


if __name__ == "__main__":
    sys.exit(main())
