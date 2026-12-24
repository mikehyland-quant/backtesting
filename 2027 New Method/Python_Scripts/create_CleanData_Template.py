from pathlib import Path
import win32com.client as win32

FOLDER = Path(r'C:\Users\micha\git-projects\backtesting\2027 New Method\Clean Data')
SOURCE = FOLDER / 'Sector_Communications_CleanData.xlsx'
if not SOURCE.exists():
    SOURCE = FOLDER / 'Sector_Communications_CleanData(1).xlsx'
OUTPUT = FOLDER / 'CleanData_Template.xlsx'
if not SOURCE.is_file():
    raise FileNotFoundError(SOURCE)
if OUTPUT.exists():
    raise FileExistsError(f'{OUTPUT} already exists. Rename it or remove it before rerunning.')

excel = win32.DispatchEx('Excel.Application')
excel.Visible = False
excel.DisplayAlerts = False
excel.ScreenUpdating = False
wb = None
try:
    wb = excel.Workbooks.Open(str(SOURCE), UpdateLinks=0, ReadOnly=True)
    excel.Calculation = -4135  # manual while editing
    ws = wb.Worksheets('VOX')
    dates = ws.Range('A2:A2492').Value2
    assert len(dates) == 2491 and dates[0][0] == 42738
    assert dates[-1][0] == 46356  # November 30, 2026
    assert all(dates[i][0] < dates[i+1][0] for i in range(len(dates)-1))
    for name in ('XLC','FCOM','IYZ'):
        assert wb.Worksheets(name).Range('A2:A2492').Value2 == dates, name
    # Preserve the native sheet, including its Excel formatting and rules.
    for col in ('B:L','P:P','R:S','Y:Z','AF:AG','AL:AL'):
        a,b = col.split(':')
        ws.Range(f'{a}2:{b}2492').ClearContents()
    # VOX has complete standard calculation formulas, with M:O starting on row 3.
    for col in ('M','N','O','Q','T','U','V','W','X','AA','AB','AC','AD','AE','AH','AI','AJ','AK'):
        start = 3 if col in ('M','N','O') else 2
        assert ws.Range(f'{col}{start}:{col}2492').HasFormula is True, col
    ws.Range('A2493:AL2522').Clear()
    ws.Name = 'Symbol_Template'
    val = wb.Worksheets('Validations')
    # VOX is column E; copy its ordinary validation formulas to column B.
    val.Range('E1:E32').Copy(Destination=val.Range('B1:B32'))
    val.Range('B1').Value2 = 'Symbol_Template'
    val.Range('B2').ClearContents()  # first eligible date supplied for each instrument
    for row in range(3,26):
        c = val.Range(f'B{row}')
        if c.HasFormula:
            f = c.Formula
            c.Formula = '=IF($B$2="","",' + f[1:] + ')'
    val.Range('B28:B32').ClearContents()
    val.Range('C1:E32').Clear()
    val.Range('B28:C28').HorizontalAlignment = -4108
    # Keep audit headers and formatting, remove observations.
    audit = wb.Worksheets('Distribution Audit')
    last = audit.UsedRange.Row + audit.UsedRange.Rows.Count - 1
    if last >= 2:
        audit.Range(f'A2:L{last}').ClearContents()
    readme = wb.Worksheets('README')
    readme.Range('B9').Value2 = '60 trading days following inception (first trading day counts as day 1; day 61 is first eligible) or applicable material strategy change.'
    readme.Range('B11').Value2 = 'Blank reusable template. Populate source data, confirm distribution coverage, review discrepancies and apply instrument-specific seasoning before research use.'
    for name in ('XLC','FCOM','IYZ'):
        wb.Worksheets(name).Delete()
    for sheet in wb.Worksheets:
        sheet.Activate()
        excel.ActiveWindow.FreezePanes = False
    wb.Worksheets('README').Activate()
    excel.Calculation = -4105
    excel.CalculateFullRebuild()
    assert ws.Range('A2:A2492').Value2 == dates
    assert excel.WorksheetFunction.CountA(ws.Range('B2:L2492')) == 0
    assert excel.WorksheetFunction.CountIf(ws.Range('AK2:AK2492'), True) == 0
    assert wb.Worksheets.Count == 5
    wb.SaveAs(str(OUTPUT), FileFormat=51)
    print(f'Created {OUTPUT}')
    print('Verified 2,491 dates, five tabs, empty raw inputs, no passed final validations.')
finally:
    if wb is not None:
        wb.Close(SaveChanges=False)
    excel.Quit()
