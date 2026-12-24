"""Populate the approved CleanData template using installed Microsoft Excel."""
import csv
import io
import math
import re
import zipfile
from datetime import date, timedelta
from pathlib import Path
import win32com.client as win32

FOLDER = Path(r'C:\Users\micha\git-projects\backtesting\2027 New Method\Clean Data')
ZIP_FILE = Path(r'C:\Users\micha\Downloads\Region_EuropeEurozone_RawData.zip')
TEMPLATE = FOLDER / 'AAA_CleanData_Template.xlsx'
OUTPUT = FOLDER / 'Region_EuropeEurozone_CleanData.xlsx'
SYMBOLS = ['BBEU', 'EZU', 'FEZ', 'IEUR', 'IEV', 'VGK']
N = 2491
LAST = N + 1
EPOCH = date(1899, 12, 30)
HEADERS = ['Date', 'IBKR Close', 'Issuer Distribution Amt', 'Yahoo Stock Split',
           'Yahoo Open', 'Yahoo High', 'Yahoo Low', 'Yahoo Close', 'Yahoo Volume',
           'Yahoo Dividend', 'Yahoo Cap Gains', 'Yahoo Adj Close']

def number(s):
    if not s.strip():
        return None
    x = float(s)
    if not math.isfinite(x):
        raise ValueError(f'Nonfinite number: {s}')
    return x

# Read and validate all CSVs before opening Excel.
data = {}
with zipfile.ZipFile(ZIP_FILE) as z:
    for sym in SYMBOLS:
        with z.open(sym + '.csv') as f:
            reader = csv.reader(io.TextIOWrapper(f, encoding='utf-8-sig', newline=''))
            if next(reader) != HEADERS:
                raise ValueError(f'{sym}: unexpected CSV headers')
            rows = []
            for r in reader:
                if len(r) != 12:
                    raise ValueError(f'{sym}: malformed CSV row: {r}')
                rows.append((date.fromisoformat(r[0]), tuple(number(v) for v in r[1:])))
        dates = [d for d, _ in rows]
        if len(dates) != N or dates != sorted(set(dates)):
            raise ValueError(f'{sym}: unexpected date count/order')
        data[sym] = rows
        print(f'{sym}: {len(rows)} CSV rows read')

if not TEMPLATE.is_file():
    raise FileNotFoundError(TEMPLATE)
if OUTPUT.exists():
    raise FileExistsError(f'Output already exists. Rename or delete it first: {OUTPUT}')

excel = win32.DispatchEx('Excel.Application')
wb = None
try:
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False
    excel.EnableEvents = False
    wb = excel.Workbooks.Open(str(TEMPLATE), UpdateLinks=0, ReadOnly=True)
    excel.Calculation = -4135  # manual
    base = wb.Worksheets('Symbol_Template')
    val = wb.Worksheets('Validations')
    audit = wb.Worksheets('Distribution Audit')
    if wb.Date1904:
        raise ValueError('Unexpected 1904 date system')
    if list(base.Range('A1:L1').Value2[0]) != HEADERS:
        raise ValueError('Template header mismatch')
    master_dates = [EPOCH + timedelta(days=int(x[0])) for x in base.Range(f'A2:A{LAST}').Value2]
    for sym, rows in data.items():
        if [d for d, _ in rows] != master_dates:
            raise ValueError(f'{sym}: exact date grid mismatch')
    if master_dates[0] != date(2017,1,3) or master_dates[-1] != date(2026,11,30):
        raise ValueError('Unexpected master date endpoints')
    print('All six date grids match the template exactly.')
    # Capture original validation formulas before deleting the generic sheet.
    original = [val.Cells(r,2).Formula for r in range(3,26)]
    if not all(isinstance(f,str) and f.startswith('=') for f in original):
        raise ValueError('Unexpected Validations formula layout')
    # Trim excess formatted rows, not actual date rows.
    base.Rows(f'{LAST+1}:2522').Delete()
    desc = wb.Worksheets('Column Descriptions')
    desc.Rows('40:16385').Delete()  # 38 descriptions plus header
    eligible = {}
    first_seen = {}
    audit_rows = []
    for sym in SYMBOLS:
        print(f'Populating {sym}...')
        base.Copy(After=wb.Worksheets(wb.Worksheets.Count))
        ws = wb.Worksheets(wb.Worksheets.Count)
        ws.Name = sym
        values = tuple(v for _, v in data[sym])
        ws.Range(f'B2:L{LAST}').Value2 = values
        # Data fields remain untouched; identify first available market price.
        live = [i for i,v in enumerate(values) if (v[0] is not None and v[0]>0) or (v[6] is not None and v[6]>0)]
        if not live:
            raise ValueError(f'{sym}: no price history')
        first = live[0]
        first_seen[sym] = first
        # Five funds predate the research window. BBEU starts within it.
        if sym == 'BBEU' and first == 0:
            raise ValueError('Unexpected BBEU inception data')
        if sym != 'BBEU' and first != 0:
            raise ValueError(f'{sym}: unexpected late start; review seasoning')
        start = first + 60 if first else 0
        if start >= N:
            raise ValueError(f'{sym}: no eligible dates')
        eligible[sym] = start
        # Keep AH unchanged. Blank research fields before eligibility.
        if start:
            ws.Range(f'AI2:AJ{start+1}').ClearContents()
            ws.Range(f'AK2:AK{start+1}').Value2 = False
            if first:
                ws.Range(f'AL2:AL{first+1}').Value2 = 'Pre-inception.'
            ws.Range(f'AL{first+2}:AL{start+1}').Value2 = 'Seasoning period.'
        # Preserve native formatting and formula logic; do not approve overrides.
        for i,(d,v) in enumerate(data[sym]):
            issuer, div, cg = v[1], v[8], v[9]
            if any(x is not None and x != 0 for x in (issuer,div,cg)):
                audit_rows.append((sym,i+2,d,issuer,div,cg,i>=start))
        ws.Activate()
        excel.ActiveWindow.FreezePanes = False
    # Rebuild the existing validation layout, one column per ETF.
    for j,sym in enumerate(SYMBOLS,2):
        col = chr(64+j)
        val.Range('B1:B32').Copy(Destination=val.Range(f'{col}1:{col}32'))
        val.Columns(col).ColumnWidth = val.Columns('B').ColumnWidth
        val.Cells(1,j).Value2 = sym
        start = eligible[sym]
        first = first_seen[sym]
        serial = (master_dates[start]-EPOCH).days
        val.Cells(2,j).Value2 = serial
        for r,f in enumerate(original,3):
            # Only the symbol tab and validation-column references change.
            f = f.replace('Symbol_Template', sym)
            f = re.sub(r'(?<![A-Za-z0-9_!:$])(?P<d>\$?)B(?=\$?\d+\b)',
                       lambda m: m.group('d')+col, f)
            val.Cells(r,j).Formula = f
        val.Cells(28,j).Value2 = 'None'
        val.Cells(29,j).ClearContents()
        val.Cells(30,j).Value2 = serial
        val.Cells(31,j).Value2 = start-first
        val.Cells(32,j).Value2 = sum(any(x is not None and x!=0 for x in (v[1],v[8],v[9])) for _,v in data[sym][first:start])
    val.Range('B28:G28').HorizontalAlignment = -4108
    # Rebuild preliminary distribution audit from actual raw records.
    audit.Range('A2:L157').ClearContents()
    for k,(sym,r,d,issuer,div,cg,ok) in enumerate(audit_rows,2):
        # Use native template row formatting if more rows are needed.
        if k>157:
            audit.Range('A2:L2').Copy()
            audit.Range(f'A{k}:L{k}').PasteSpecial(Paste=-4122)  # formats only
        audit.Range(f'A{k}:L{k}').Value2 = ((sym,(d-EPOCH).days,div,cg,None,None,None,None,
            'Issuer input' if issuer is not None else 'Yahoo only',
            'Review required' if issuer is None else 'Not reconciled',
            'Pending reconciliation', 'Eligible' if ok else 'Excluded'),)
        audit.Cells(k,5).Formula = f'=IF(ISNUMBER({sym}!AJ{r}),{sym}!AJ{r},"")'
        audit.Cells(k,6).Formula = f'=IF(ISNUMBER(E{k}),E{k}-SUM(C{k}:D{k}),"")'
    if audit.AutoFilterMode:
        audit.AutoFilterMode=False
    # Apply AutoFilter if supported.
    try:
        if audit.AutoFilterMode:
            audit.AutoFilterMode = False

        audit.Range(
            f'A1:L{max(2, len(audit_rows) + 1)}'
        ).AutoFilter()

    except Exception:
        print("Distribution Audit: AutoFilter skipped.")
    # Generic source columns G/H remain blank until original split basis is verified.
    base.Delete()
    wb.Worksheets('README').Range('B11').Value2 = (
        'Preliminary Europe/Eurozone build. BBEU earlier issuer history and reverse split require review. '
        'All instruments require distribution and price reconciliation before research use. '
        'No manual overrides approved. Audit original distribution and split factor pending verification.')
    for ws in wb.Worksheets:
        ws.Activate()
        excel.ActiveWindow.FreezePanes = False
    wb.Worksheets('Validations').Activate()
    excel.Calculation = -4105  # automatic
    excel.CalculateFullRebuild()
    # Confirm every date and raw input survived native Excel import.
    for sym in SYMBOLS:
        ws=wb.Worksheets(sym)
        assert tuple(x[0] for x in ws.Range(f'A2:A{LAST}').Value2)==tuple((d-EPOCH).days for d in master_dates)
        actual=ws.Range(f'B2:L{LAST}').Value2
        for i,(got,(_,want)) in enumerate(zip(actual,data[sym]),2):
            for a,b in zip(got,want):
                if a is None or b is None:
                    if a is not None or b is not None: raise ValueError(f'{sym}: blank mismatch row {i}')
                elif not math.isclose(a,b,rel_tol=1e-14,abs_tol=1e-14):
                    raise ValueError(f'{sym}: numeric mismatch row {i}')
        print(f'{sym}: raw inputs verified; first eligible {master_dates[eligible[sym]]}')
    wb.SaveAs(str(OUTPUT), FileFormat=51)
    print(f'\nSaved: {OUTPUT}\nPreliminary workbook only; reconciliation remains outstanding.')
finally:
    if wb is not None:
        wb.Close(SaveChanges=False)
    excel.Quit()
