
"""Populate the approved CleanData template using installed Microsoft Excel."""

import csv
import io
import math
import re
import zipfile
from datetime import date, timedelta
from pathlib import Path
import win32com.client as win32

# ==================================================
# FILE PATHS AND SETTINGS
# ==================================================

FOLDER = Path(
    r'C:\Users\micha\git-projects\backtesting\2027 New Method\Clean Data'
)

ZIP_FILE = Path(
    r'C:\Users\micha\Downloads\Region_EmMktsEq_RawData.zip'
)

TEMPLATE = FOLDER / 'AAA_CleanData_Template.xlsx'
OUTPUT = FOLDER / 'Region_EmMktsEq_CleanData.xlsx'

SYMBOLS = [
    'AVEM', 'BBEM', 'EEM', 'FNDE',
    'IEMG', 'SCHE', 'SPEM', 'VWO'
]

N = 2491
LAST = N + 1
EPOCH = date(1899, 12, 30)

HEADERS = [
    'Date',
    'IBKR Close',
    'Issuer Distribution Amt',
    'Yahoo Stock Split',
    'Yahoo Open',
    'Yahoo High',
    'Yahoo Low',
    'Yahoo Close',
    'Yahoo Volume',
    'Yahoo Dividend',
    'Yahoo Cap Gains',
    'Yahoo Adj Close'
]

# ==================================================
# NUMERIC DATA CONVERSION
# ==================================================

def number(s):

    if not s.strip():
        return None

    x = float(s)

    if not math.isfinite(x):
        raise ValueError(f'Nonfinite number: {s}')

    return x


# ==================================================
# READ AND VALIDATE CSV FILES
# ==================================================

data = {}

with zipfile.ZipFile(ZIP_FILE) as z:

    for sym in SYMBOLS:

        with z.open(sym + '.csv') as f:

            reader = csv.reader(
                io.TextIOWrapper(
                    f,
                    encoding='utf-8-sig',
                    newline=''
                )
            )

            if next(reader) != HEADERS:
                raise ValueError(
                    f'{sym}: unexpected CSV headers'
                )

            rows = []

            for r in reader:

                if len(r) != 12:
                    raise ValueError(
                        f'{sym}: malformed CSV row: {r}'
                    )

                rows.append(
                    (
                        date.fromisoformat(r[0]),
                        tuple(number(v) for v in r[1:])
                    )
                )

        dates = [d for d, _ in rows]

        if len(dates) != N or dates != sorted(set(dates)):
            raise ValueError(
                f'{sym}: unexpected date count/order'
            )

        data[sym] = rows

        print(f'{sym}: {len(rows)} CSV rows read')


# ==================================================
# CHECK INPUT AND OUTPUT FILES
# ==================================================

if not TEMPLATE.is_file():
    raise FileNotFoundError(TEMPLATE)

if OUTPUT.exists():
    raise FileExistsError(
        f'Output already exists. '
        f'Rename or delete it first: {OUTPUT}'
    )


# ==================================================
# START MICROSOFT EXCEL
# ==================================================

excel = win32.DispatchEx('Excel.Application')
wb = None

try:

    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False
    excel.EnableEvents = False

    wb = excel.Workbooks.Open(
        str(TEMPLATE),
        UpdateLinks=0,
        ReadOnly=True
    )

    excel.Calculation = -4135

    base = wb.Worksheets('Symbol_Template')
    val = wb.Worksheets('Validations')
    audit = wb.Worksheets('Distribution Audit')

    # ==================================================
    # VERIFY MASTER TEMPLATE
    # ==================================================

    if wb.Date1904:
        raise ValueError('Unexpected 1904 date system')

    if list(base.Range('A1:L1').Value2[0]) != HEADERS:
        raise ValueError('Template header mismatch')

    master_dates = [
        EPOCH + timedelta(days=int(x[0]))
        for x in base.Range(f'A2:A{LAST}').Value2
    ]

    for sym, rows in data.items():

        if [d for d, _ in rows] != master_dates:
            raise ValueError(
                f'{sym}: exact date grid mismatch'
            )

    if (
        master_dates[0] != date(2017, 1, 3)
        or master_dates[-1] != date(2026, 11, 30)
    ):
        raise ValueError('Unexpected master date endpoints')

    print('All eight date grids match the template exactly.')

    # Capture the original validation formulas.

    original = [
        val.Cells(r, 2).Formula
        for r in range(3, 26)
    ]

    if not all(
        isinstance(f, str) and f.startswith('=')
        for f in original
    ):
        raise ValueError(
            'Unexpected Validations formula layout'
        )

    # ==================================================
    # CLEAN UP EXCESS FORMATTED ROWS
    # ==================================================

    base.Rows(f'{LAST+1}:2522').Delete()

    desc = wb.Worksheets('Column Descriptions')
    desc.Rows('40:16385').Delete()

    eligible = {}
    first_seen = {}
    audit_rows = []

    # ==================================================
    # CREATE AND POPULATE INSTRUMENT TABS
    # ==================================================

    for sym in SYMBOLS:

        print(f'Populating {sym}...')

        base.Copy(
            After=wb.Worksheets(wb.Worksheets.Count)
        )

        ws = wb.Worksheets(wb.Worksheets.Count)
        ws.Name = sym

        values = tuple(
            v for _, v in data[sym]
        )

        # Populate hardcoded source data only.

        ws.Range(f'B2:L{LAST}').Value2 = values

        # Identify the first available closing price.

        live = [
            i for i, v in enumerate(values)
            if (
                (v[0] is not None and v[0] > 0)
                or
                (v[6] is not None and v[6] > 0)
            )
        ]

        if not live:
            raise ValueError(f'{sym}: no price history')

        first = live[0]
        first_seen[sym] = first

        expected_first = {
            'AVEM': date(2019, 9, 19),
            'BBEM': date(2023, 5, 11)
        }.get(sym, master_dates[0])

        if master_dates[first] != expected_first:
            raise ValueError(
                f'{sym}: unexpected inception date; '
                f'review seasoning'
            )

        # Apply the 60-trading-day seasoning rule.

        start = first + 60 if first else 0

        if start >= N:
            raise ValueError(
                f'{sym}: no eligible dates'
            )

        eligible[sym] = start

        # Preserve AH Clean Split.
        # Blank AI and AJ before the first eligible date.
        # Set AK Final Validation to FALSE.

        if start:

            ws.Range(
                f'AI2:AJ{start+1}'
            ).ClearContents()

            ws.Range(
                f'AK2:AK{start+1}'
            ).Value2 = False

            if first:

                ws.Range(
                    f'AL2:AL{first+1}'
                ).Value2 = 'Pre-inception.'

            ws.Range(
                f'AL{first+2}:AL{start+1}'
            ).Value2 = 'Seasoning period.'

        # Collect distribution audit observations.

        for i, (d, v) in enumerate(data[sym]):

            issuer = v[1]
            div = v[8]
            cg = v[9]

            if any(
                x is not None and x != 0
                for x in (issuer, div, cg)
            ):

                audit_rows.append(
                    (
                        sym,
                        i + 2,
                        d,
                        issuer,
                        div,
                        cg,
                        i >= start
                    )
                )

        ws.Activate()
        excel.ActiveWindow.FreezePanes = False

    # ==================================================
    # REBUILD VALIDATIONS TAB
    # ==================================================

    print('Building Validations tab...')

    for j, sym in enumerate(SYMBOLS, 2):

        col = chr(64 + j)

        val.Range('B1:B32').Copy(
            Destination=val.Range(f'{col}1:{col}32')
        )

        val.Columns(col).ColumnWidth = (
            val.Columns('B').ColumnWidth
        )

        val.Cells(1, j).Value2 = sym

        start = eligible[sym]
        first = first_seen[sym]

        serial = (
            master_dates[start] - EPOCH
        ).days

        val.Cells(2, j).Value2 = serial

        # Restore instrument-specific validation formulas.

        for r, f in enumerate(original, 3):

            f = f.replace('Symbol_Template', sym)

            f = re.sub(
                r'(?<![A-Za-z0-9_!:$])(?P<d>\$?)B(?=\$?\d+\b)',
                lambda m: m.group('d') + col,
                f
            )

            val.Cells(r, j).Formula = f

        # Seasoning section.

        if first:

            val.Cells(28, j).Value2 = (
                f'Initial exchange listing '
                f'{master_dates[first]:%m/%d/%Y}. '
                f'Standard 60-trading-day inception '
                f'seasoning applied.'
            )

            val.Cells(29, j).Value2 = (
                master_dates[first] - EPOCH
            ).days

        else:

            val.Cells(28, j).Value2 = 'None'
            val.Cells(29, j).ClearContents()

        val.Cells(30, j).Value2 = serial
        val.Cells(31, j).Value2 = start - first

        val.Cells(32, j).Value2 = sum(
            any(
                x is not None and x != 0
                for x in (v[1], v[8], v[9])
            )
            for _, v in data[sym][first:start]
        )

    # Center corporate action descriptions.

    val.Range('B28:I28').HorizontalAlignment = -4108

    # ==================================================
    # REBUILD DISTRIBUTION AUDIT
    # ==================================================

    print('Building Distribution Audit tab...')

    audit.Range('A2:L157').ClearContents()

    issuers = {
        'AVEM': 'Avantis',
        'BBEM': 'JPMorgan',
        'EEM': 'iShares',
        'IEMG': 'iShares',
        'FNDE': 'Schwab',
        'SCHE': 'Schwab',
        'SPEM': 'State Street',
        'VWO': 'Vanguard'
    }

    for k, record in enumerate(audit_rows, 2):

        sym, r, d, issuer, div, cg, ok = record

        # Extend existing native Excel formatting.

        if k > 157:

            audit.Range('A2:L2').Copy()

            audit.Range(
                f'A{k}:L{k}'
            ).PasteSpecial(Paste=-4122)

        source = (
            issuers[sym]
            if issuer is not None
            else 'Yahoo only'
        )

        status = (
            'Review required'
            if issuer is None
            else 'Not reconciled'
        )

        audit.Range(f'A{k}:L{k}').Value2 = (
            (
                sym,
                (d - EPOCH).days,
                div,
                cg,
                None,
                None,
                None,
                None,
                source,
                status,
                'Pending reconciliation',
                'Eligible' if ok else 'Excluded'
            ),
        )

        audit.Cells(k, 5).Formula = (
            f'=IF(ISNUMBER({sym}!AJ{r}),'
            f'{sym}!AJ{r},"")'
        )

        audit.Cells(k, 6).Formula = (
            f'=IF(ISNUMBER(E{k}),'
            f'E{k}-SUM(C{k}:D{k}),"")'
        )

    # AutoFilter error handling from European build.

    try:

        if audit.AutoFilterMode:
            audit.AutoFilterMode = False

        audit.Range(
            f'A1:L{max(2, len(audit_rows)+1)}'
        ).AutoFilter()

    except Exception as exc:

        print(
            f'Distribution Audit: '
            f'AutoFilter skipped: {exc}'
        )

    # ==================================================
    # DOCUMENT SPEM SPLIT ADJUSTMENT
    # ==================================================

    for k, record in enumerate(audit_rows, 2):

        sym, r, d, issuer, div, cg, ok = record

        if sym == 'SPEM' and d == date(2017, 6, 16):

            audit.Cells(k, 7).Value2 = 0.301172
            audit.Cells(k, 8).Value2 = 0.5

            audit.Cells(k, 9).Value2 = (
                'State Street issuer; split-adjusted'
            )

            audit.Cells(k, 11).Value2 = (
                'Review 2-for-1 split; '
                'original amount divided by 2'
            )

    # ==================================================
    # REMOVE GENERIC SYMBOL TEMPLATE
    # ==================================================

    base.Delete()

    # ==================================================
    # UPDATE README
    # ==================================================

    wb.Worksheets('README').Range('B11').Value2 = (
        'Preliminary emerging markets equities build. '
        'AVEM and BBEM incomplete issuer histories '
        'require review. SPEM split requires review. '
        'All instruments require distribution and price '
        'reconciliation before research use. '
        'No manual overrides approved. '
        'AVEM earlier issuer coverage and '
        '2023-06-20 missing; '
        'BBEM issuer coverage starts 2023-12-19. '
        'SPEM 2017-06-16 issuer amount 0.301172 '
        'converted to 0.150586 on post-split basis.'
    )

    # ==================================================
    # REMOVE FREEZE PANES FROM EVERY TAB
    # ==================================================

    for ws in wb.Worksheets:

        ws.Activate()
        excel.ActiveWindow.FreezePanes = False

    wb.Worksheets('Validations').Activate()

    # ==================================================
    # RECALCULATE WORKBOOK
    # ==================================================

    print('Recalculating workbook...')

    excel.Calculation = -4105
    excel.CalculateFullRebuild()

    # ==================================================
    # VERIFY DATES AND RAW SOURCE DATA
    # ==================================================

    print('Verifying imported data...')

    for sym in SYMBOLS:

        ws = wb.Worksheets(sym)

        actual_dates = tuple(
            x[0]
            for x in ws.Range(f'A2:A{LAST}').Value2
        )

        expected_dates = tuple(
            (d - EPOCH).days
            for d in master_dates
        )

        if actual_dates != expected_dates:

            raise ValueError(
                f'{sym}: final date verification failed'
            )

        actual = ws.Range(f'B2:L{LAST}').Value2

        for i, (got, (_, want)) in enumerate(
            zip(actual, data[sym]),
            2
        ):

            for a, b in zip(got, want):

                if a is None or b is None:

                    if a is not None or b is not None:

                        raise ValueError(
                            f'{sym}: blank mismatch row {i}'
                        )

                elif not math.isclose(
                    a,
                    b,
                    rel_tol=1e-14,
                    abs_tol=1e-14
                ):

                    raise ValueError(
                        f'{sym}: numeric mismatch row {i}'
                    )

        print(
            f'{sym}: raw inputs verified; '
            f'first eligible '
            f'{master_dates[eligible[sym]]}'
        )

    # ==================================================
    # SAVE COMPLETED WORKBOOK
    # ==================================================

    print('Saving workbook...')

    wb.SaveAs(
        str(OUTPUT),
        FileFormat=51
    )

    print('\n' + '=' * 60)
    print('PROCESS COMPLETE')
    print('=' * 60)

    print(f'Instruments processed: {len(SYMBOLS)}')
    print(f'Trading dates per instrument: {N}')
    print(f'Saved: {OUTPUT}')

    print(
        'Preliminary workbook only; '
        'reconciliation remains outstanding.'
    )

finally:

    if wb is not None:
        wb.Close(SaveChanges=False)

    excel.Quit()
