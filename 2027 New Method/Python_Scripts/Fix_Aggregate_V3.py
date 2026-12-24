from pathlib import Path
from copy import deepcopy
from datetime import datetime
import shutil
from openpyxl import load_workbook
from openpyxl.formatting.formatting import ConditionalFormattingList

ROOT = Path(__file__).resolve().parent
TARGET = ROOT / 'Aggregate_ETF_Data_V3.xlsx'
REFERENCE = ROOT / 'Sector_Utilities_V3.xlsx'
BACKUP = ROOT / 'OLD' / 'Aggregate_ETF_Data_V3_before_final_fix.xlsx'
TEMP = ROOT / 'Aggregate_ETF_Data_V3.tmp.xlsx'
DATES = {'BBAG': datetime(2023,6,12), 'BKAG': datetime(2020,9,1)}
SYMBOLS = ['AGG','BBAG','BKAG','BND','IUSB','SCHZ','SPAB']

def fix(source, reference, output):
    wb = load_workbook(source)
    ref = load_workbook(reference)
    template = ref['XLU']
    assert sum(len(v) for v in template.conditional_formatting._cf_rules.values()) == 38
    for symbol in SYMBOLS:
        ws = wb[symbol]
        assert [ws.cell(1,c).value for c in range(1,29)] == [template.cell(1,c).value for c in range(1,29)]
        end = max(r for r in range(2,ws.max_row+1) if isinstance(ws.cell(r,1).value,datetime))
        assert end == 2492
        start = next(ws.cell(r,1).value for r in range(2,end+1) if isinstance(ws.cell(r,21).value,(int,float)))
        assert start == DATES.get(symbol,datetime(2017,1,3)), (symbol,start)
        for r in range(2,ws.max_row+1):
            cell = ws.cell(r,20)
            if cell.value == '=\"\"': cell.value = None
            elif cell.data_type == 'f': raise ValueError(f'Unexpected formula {symbol}!{cell.coordinate}')
        for row in ws.iter_rows(min_row=end+1):
            if any(c.value is not None for c in row): raise ValueError(f'{symbol}: nonempty trailing row')
        if ws.max_row > end: ws.delete_rows(end+1,ws.max_row-end)
        ws.conditional_formatting = ConditionalFormattingList()
        for area,rules in template.conditional_formatting._cf_rules.items():
            for original in rules:
                rule = deepcopy(original)
                rule.dxfId = None
                rule.formula = [f.replace('DATE(2017,1,3)',f'DATE({start.year},{start.month},{start.day})') for f in rule.formula]
                ws.conditional_formatting.add(str(area.sqref),rule)
        print(f'{symbol}: {end-1} dates, 38 rules, eligible {start.date()}')
    wb.save(output)
    check = load_workbook(output)
    original = load_workbook(source)
    for symbol in SYMBOLS:
        a,b = original[symbol],check[symbol]
        assert b.max_row == 2492
        assert sum(len(v) for v in b.conditional_formatting._cf_rules.values()) == 38
        for r in range(1,2493):
            for c in range(1,29):
                expected = a.cell(r,c).value
                if c == 20 and expected == '=\"\"': expected = None
                assert b.cell(r,c).value == expected,(symbol,r,c)
    print('Verified all dated rows, headers, summaries and formatting rule counts.')

if __name__ == '__main__':
    if not TARGET.exists() or not REFERENCE.exists():
        raise FileNotFoundError('Keep current Aggregate and Utilities V3 files beside this script.')
    BACKUP.parent.mkdir(exist_ok=True)
    if BACKUP.exists(): raise FileExistsError(f'Backup already exists: {BACKUP}; retain or rename it before rerunning.')
    fix(TARGET, REFERENCE, TEMP)
    shutil.copy2(TARGET,BACKUP)
    TEMP.replace(TARGET)
    print('Replaced:',TARGET,'\nBackup:',BACKUP)
