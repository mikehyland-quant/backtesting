"""Format individual InitialPairs workbooks in this script's folder.

Run with Python on Windows with Microsoft Excel and pywin32 installed.
No statistics are recalculated by this script. The AAA master is excluded.
Originals are backed up before any workbook is changed.
"""
from pathlib import Path
from datetime import datetime
import shutil
import argparse

MASTER_NAMES = {'aaa_stats_initialpairs.xlsx', 'stats_initialpairs.xlsx'}
REQUIRED = ('Pair Summary', 'Correlation', 'Cointegration', 'Volatility', 'Sharpe Ratio')
RESERVED = {'average', 'best', 'worst'}
XL_UP = -4162
XL_TO_LEFT = -4159
XL_PASTE_FORMATS = -4122
XL_PASTE_COLUMN_WIDTHS = 8
XL_LOWEST = 1
XL_PERCENTILE = 5
XL_HIGHEST = 2
XL_CALC_MANUAL = -4135


def rgb(r, g, b):
    return r + 256*g + 65536*b


def average_range(ws):
    last_col = ws.Cells(1, ws.Columns.Count).End(XL_TO_LEFT).Column
    headers = [str(ws.Cells(1, c).Value or '').strip() for c in range(1, last_col+1)]
    if 'Average' not in headers or headers[0] != 'Pair':
        raise ValueError(f'{ws.Name}: unexpected header layout: {headers}')
    col = headers.index('Average') + 1
    last_row = ws.Cells(ws.Rows.Count, 1).End(XL_UP).Row
    rows = [r for r in range(2, last_row+1)
            if str(ws.Cells(r, 1).Value or '').strip()
            and str(ws.Cells(r, 1).Value).strip().lower() not in RESERVED]
    if not rows or rows != list(range(2, rows[-1]+1)):
        raise ValueError(f'{ws.Name}: unexpected noncontiguous pair rows')
    return ws.Range(ws.Cells(2, col), ws.Cells(rows[-1], col)), last_row, last_col


def color_scale(ws, target, high_green):
    # These statistical tabs use only the Average-column color scale.
    # Remove previous rules so repeated runs do not create duplicates.
    ws.UsedRange.FormatConditions.Delete()
    rule = target.FormatConditions.AddColorScale(3)
    for i, typ, color in [(1, XL_LOWEST, rgb(248,105,107) if high_green else rgb(99,190,123)),
                          (2, XL_PERCENTILE, rgb(255,235,132)),
                          (3, XL_HIGHEST, rgb(99,190,123) if high_green else rgb(248,105,107))]:
        criterion = rule.ColorScaleCriteria(i)
        criterion.Type = typ
        if i == 2:
            criterion.Value = 50
        criterion.FormatColor.Color = color


def format_book(excel, path):
    wb = excel.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=False)
    try:
        if wb.ReadOnly:
            raise PermissionError(f'Workbook is read-only: {path.name}')
        names = [ws.Name for ws in wb.Worksheets]
        missing = [n for n in REQUIRED if n not in names]
        if missing:
            raise ValueError(f'{path.name}: missing tabs {missing}; run recalc_InitialPairs.py first')
        co = wb.Worksheets('Cointegration')
        vol = wb.Worksheets('Volatility')
        sh = wb.Worksheets('Sharpe Ratio')
        co_target, co_rows, co_cols = average_range(co)
        vol_target, vol_rows, vol_cols = average_range(vol)
        sh_target, sh_rows, sh_cols = average_range(sh)
        if (co_rows, co_cols) != (vol_rows, vol_cols) or (co_rows, co_cols) != (sh_rows, sh_cols):
            raise ValueError(f'{path.name}: inconsistent statistical table dimensions')
        if co.Range(f'A1:A{co_rows}').Value != vol.Range(f'A1:A{vol_rows}').Value or co.Range(f'A1:A{co_rows}').Value != sh.Range(f'A1:A{sh_rows}').Value:
            raise ValueError(f'{path.name}: pair order differs among statistics tabs')
        # Move the two new tabs, preserving all other sheet ordering.
        if vol.Index != co.Index + 1:
            vol.Move(After=co)
        if sh.Index != vol.Index + 1:
            sh.Move(After=vol)
        # Copy Cointegration formatting only; do not copy cell contents.
        src = co.Range(co.Cells(1,1), co.Cells(co_rows,co_cols))
        dst = vol.Range(vol.Cells(1,1), vol.Cells(vol_rows,vol_cols))
        vol_values = dst.Value2
        src.Copy()
        dst.PasteSpecial(Paste=XL_PASTE_FORMATS)
        dst.PasteSpecial(Paste=XL_PASTE_COLUMN_WIDTHS)
        excel.CutCopyMode = False
        for r in range(1, co_rows+1):
            vol.Rows(r).RowHeight = co.Rows(r).RowHeight
        # Use same low-green scale as Cointegration, even if missing in source.
        color_scale(vol, vol_target, False)
        # Signed four-decimal format for all statistics, including summary rows.
        sh.Range(sh.Cells(2,2), sh.Cells(sh_rows,sh_cols)).NumberFormat = '0.0000;-0.0000;0.0000'
        color_scale(sh, sh_target, True)
        if dst.Value2 != vol_values:
            raise RuntimeError(f'{path.name}: volatility values unexpectedly changed')
        if vol.Index != co.Index+1 or sh.Index != vol.Index+1:
            raise RuntimeError(f'{path.name}: unexpected sheet order')
        wb.Save()
    finally:
        wb.Close(SaveChanges=False)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--folder', type=Path, default=Path(__file__).resolve().parent)
    args = parser.parse_args()
    folder = args.folder.resolve()
    files = sorted(p for p in folder.glob('*_InitialPairs.xlsx')
                   if not p.name.startswith('~$') and p.name.casefold() not in MASTER_NAMES
                   and not p.name.casefold().startswith('aaa_'))
    if not files:
        raise SystemExit(f'No individual InitialPairs files found in {folder}')
    import win32com.client as win32
    backup = folder / ('format_backup_' + datetime.now().strftime('%Y%m%d_%H%M%S_%f'))
    backup.mkdir()
    for path in files:
        shutil.copy2(path, backup/path.name)
    print(f'Backup: {backup}', flush=True)
    excel = win32.DispatchEx('Excel.Application')
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False
    excel.EnableEvents = False
    # Excel requires an open workbook before calculation mode can be changed.
    control = excel.Workbooks.Add()
    failures = []
    try:
        excel.Calculation = XL_CALC_MANUAL
        excel.CalculateBeforeSave = False
        for path in files:
            print(f'Formatting {path.name} ...', flush=True)
            try:
                format_book(excel, path)
            except Exception as exc:
                failures.append(path.name)
                print(f'  FAILED: {exc}', flush=True)
            else:
                print('  Saved', flush=True)
    finally:
        control.Close(SaveChanges=False)
        excel.Quit()
    print(f'Complete: {len(files)-len(failures)}/{len(files)} workbooks; master excluded.')
    if failures:
        raise SystemExit('Failed: ' + ', '.join(failures))


if __name__ == '__main__':
    main()
