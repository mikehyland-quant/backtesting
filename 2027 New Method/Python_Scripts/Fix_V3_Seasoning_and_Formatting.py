from pathlib import Path
from datetime import datetime, date
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from openpyxl.formatting.rule import FormulaRule
from openpyxl.formatting.formatting import ConditionalFormattingList
import argparse

ROOT = Path(__file__).resolve().parent
COLORS = {'gray':'E7E6E6','red':'FFC7CE','yellow':'FFF2CC','orange':'FCE4D6','white':'FFFFFF'}
SEASON_START = {'BBAG':date(2023,2,1),'BKAG':date(2020,4,24),'XLC':date(2018,6,19)}
SEASONED = {'BBAG':date(2023,6,12),'BKAG':date(2020,9,1),'XLC':date(2018,10,25)}

def fix(source, destination):
    wb = load_workbook(source)
    count = 0
    exclusions = []
    for ws in wb:
        if ws['A1'].value != 'Date' or ws['U1'].value != 'Research Close':
            continue
        rows = [r for r in range(2,ws.max_row+1) if isinstance(ws.cell(r,1).value,(date,datetime))]
        if not rows: continue
        last = rows[-1]
        first = next((r for r in rows if isinstance(ws.cell(r,21).value,(int,float))),None)
        if first is None: raise ValueError(f'{ws.title}: no numeric research close')
        start = ws.cell(first,1).value
        if isinstance(start,datetime): start = start.date()
        if ws.title in SEASONED:
            cutoff_date = SEASONED[ws.title]
            if start not in (SEASON_START[ws.title], cutoff_date):
                raise ValueError(f'{ws.title}: unexpected start {start}')
            excluded = [r for r in rows if SEASON_START[ws.title] <= ws.cell(r,1).value.date() < cutoff_date]
            if len(excluded) != 90:
                raise ValueError(f'{ws.title}: expected 90 calendar trading rows, found {len(excluded)}')
            dividends = sum(isinstance(ws.cell(r,22).value,(int,float)) and ws.cell(r,22).value != 0 for r in excluded)
            for r in excluded:
                for c in range(21,26):
                    ws.cell(r,c).value = None
                    ws.cell(r,c).fill = PatternFill('solid',fgColor=COLORS['gray'])
            start = cutoff_date
            first = next(r for r in rows if isinstance(ws.cell(r,21).value,(int,float)))
            if ws.cell(first,1).value.date() != start:
                raise ValueError(f'{ws.title}: missing expected first eligible close')
            exclusions.append((ws.title,SEASON_START[ws.title],start,90,dividends))
        ws.conditional_formatting = ConditionalFormattingList()
        cutoff = f'DATE({start.year},{start.month},{start.day})'
        eligible = f'$A2>={cutoff}'
        def rule(col, formula, color):
            ws.conditional_formatting.add(f'{col}2:{col}{last}', FormulaRule(formula=[formula],fill=PatternFill('solid',fgColor=COLORS[color]),stopIfTrue=True))
        for col in ('N','Q','R','S','U','V','W','X','Y'):
            # Keep raw validation visible during seasoning; gray validation only when both raw closes absent before eligibility.
            gray = f'AND($A2<{cutoff},COUNT($B2:$C2)=0)' if col in ('N','Q','R','S') else f'$A2<{cutoff}'
            rule(col,gray,'gray')
            if col in ('N','Q','R','S'):
                rule(col,f'AND({eligible},{col}2="No Data")','red')
                rule(col,f'OR({col}2="Investigate",{col}2="Review Split")','orange')
                rule(col,f'OR({col}2="Single Source",{col}2="Minor Difference",{col}2="Provisional",{col}2="Not Tested",{col}2="No Data")','yellow')
            elif col in ('U','V'):
                rule(col,f'AND({eligible},NOT(ISNUMBER({col}2)))','red')
                if col=='U': rule(col,'$W2="Yahoo"','yellow')
                else: rule(col,'ISNUMBER(SEARCH("Yahoo",$X2))','yellow')
            elif col in ('W','X'):
                rule(col,f'AND({eligible},{col}2="")','red')
                rule(col,f'ISNUMBER(SEARCH("Yahoo",{col}2))','yellow')
            rule(col,'TRUE','white')
        count += 1
        print(f'  {ws.title}: first eligible {start}, {len(ws.conditional_formatting)} formatted ranges',flush=True)
    if not count: raise ValueError('No ETF worksheets found')
    if exclusions:
        if 'Seasoning' in wb: del wb['Seasoning']
        log = wb.create_sheet('Seasoning')
        log.append(['ETF','Seasoning start','First eligible date','Trading days excluded','Nonzero distributions removed from research columns'])
        for record in exclusions: log.append(record)
        for col in 'ABCDE': log.column_dimensions[col].width = 28
        log.column_dimensions['E'].width = 65
        log.freeze_panes = 'A2'
        if 'Distribution Audit' in wb:
            audit = wb['Distribution Audit']
            col = audit.max_column + 1
            audit.cell(1,col,'Seasoning eligibility')
            for r in range(2,audit.max_row+1):
                symbol, d = audit.cell(r,1).value,audit.cell(r,2).value
                if symbol not in SEASONED: continue
                if isinstance(d,datetime): d=d.date()
                elif isinstance(d,str):
                    try: d=date.fromisoformat(d[:10])
                    except ValueError: continue
                if isinstance(d,date) and SEASON_START[symbol] <= d < SEASONED[symbol]:
                    audit.cell(r,col,'Excluded - seasoning')
            audit.column_dimensions[audit.cell(1,col).column_letter].width = 28
    temp = destination.with_name(destination.stem+'.tmp.xlsx')
    wb.save(temp)
    wb.close()
    check = load_workbook(temp)
    assert sum(bool(len(s.conditional_formatting)) for s in check if s['A1'].value=='Date' and s['U1'].value=='Research Close') == count
    for symbol, begin, end, days, dividends in exclusions:
        sheet = check[symbol]
        for row in sheet.iter_rows(min_row=2,max_col=25,values_only=True):
            if isinstance(row[0],datetime) and begin <= row[0].date() < end:
                assert all(v is None for v in row[20:25]), symbol
    check.close()
    temp.replace(destination)
    print(f'Saved {destination.name}',flush=True)

if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--file', help='Process one exact workbook filename from old')
    args = parser.parse_args()
    sources = sorted((ROOT/'old').glob('*_V3.xlsx'))
    if args.file: sources = [p for p in sources if p.name == args.file]
    if not sources: raise SystemExit('No matching V3 workbooks in old folder.')
    for source in sources:
        print(f'Processing {source.name}',flush=True)
        fix(source, ROOT/source.name)
