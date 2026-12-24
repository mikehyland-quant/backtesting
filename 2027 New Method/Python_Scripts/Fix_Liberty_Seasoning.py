from pathlib import Path
from datetime import datetime
from copy import copy
import shutil
import openpyxl
from openpyxl.utils.datetime import from_excel
from openpyxl.workbook.properties import CalcProperties

path = Path('Corp_Liberty_CleanData.xlsx')
backup = path.with_name(path.stem + '_BeforeSeasoningFix.xlsx')
if backup.exists():
    raise SystemExit(f'Backup already exists: {backup}. Rename it before rerunning.')
w = openpyxl.load_workbook(path)
v = w['Validations']
symbols = 'BATRA BATRK FWONA FWONK FWONB GLIBA GLIBK LBTYA LBTYK LILA LILAK LLYVA LLYVK'.split()
cols = {c.value:c.column for c in v[1] if c.value in symbols}
assert set(cols)==set(symbols), 'Missing symbol in Validations'
for sym in ('GLIBA','GLIBK'):
    c=cols[sym]
    for r in (29,30):
        d=v.cell(r,c).value
        if isinstance(d,datetime) and d.year==2026:
            v.cell(r,c).value=d.replace(year=2025)
calendar=[w[symbols[0]].cell(r,1).value for r in range(2,2493)]
assert all(isinstance(d,datetime) for d in calendar) and len(set(calendar))==2491
for sym in symbols:
    s=w[sym]
    assert [s.cell(r,1).value for r in range(2,2493)]==calendar, f'{sym}: calendar mismatch'
    assert not any(s.cell(r,c).value is not None for r in range(2493,s.max_row+1) for c in range(1,39)), f'{sym}: unexpected extra data'
    event=v.cell(29,cols[sym]).value
    first=v.cell(30,cols[sym]).value
    assert event in calendar and first in calendar and first>=event, f'{sym}: invalid dates'
    print(f'{sym}: event {event:%Y-%m-%d}, first clean {first:%Y-%m-%d}, row {calendar.index(first)+2}, seasoning sessions {calendar.index(first)-calendar.index(event)}')
    for r,d in enumerate(calendar,2):
        old=s.cell(r,38).value
        if d<first:
            s.cell(r,35).value=None
            s.cell(r,36).value=None
            s.cell(r,37).value=False
            s.cell(r,38).value='Seasoning period.' if d>=event else 'Pre-corporate action.'
        else:
            s.cell(r,35).value=f'=IF(ISNUMBER(Y{r}),Y{r},IF(ISNUMBER(X{r}),X{r},FALSE))'
            s.cell(r,36).value=f'=IF(ISNUMBER(AF{r}),AF{r},IF(ISNUMBER(AE{r}),AE{r},FALSE))'
            s.cell(r,37).value=f'=AND(AH{r},ISNUMBER(AI{r}),AI{r}>0,ISNUMBER(AJ{r}))'
            if s.cell(r,2).value is None and s.cell(r,8).value is None:
                s.cell(r,38).value='Outside source coverage.'
            elif old in ('Excluded by V3 eligibility.','Outside source coverage.','Seasoning period.','Pre-corporate action.'):
                s.cell(r,38).value=None
    if s.max_row>2492:
        s.delete_rows(2493,s.max_row-2492)
    fonts={}
    for row in s.iter_rows(min_row=1,max_row=2492,min_col=1,max_col=38):
        for cell in row:
            key=cell._style.fontId if cell.has_style else 0
            if key not in fonts:
                f=copy(cell.font); f.name='Arial'; f.sz=10; fonts[key]=f
            cell.font=fonts[key]
    for dim in list(s.column_dimensions.values())+list(s.row_dimensions.values()):
        f=copy(dim.font); f.name='Arial'; f.sz=10; dim.font=f
    s.auto_filter.ref='A1:AL2492'
w.calculation=CalcProperties(calcMode='auto',fullCalcOnLoad=True,forceFullCalc=True)
shutil.copy2(path,backup)
tmp=path.with_name(path.stem+'_tmp.xlsx')
w.save(tmp)
tmp.replace(path)
print(f'Updated {path}; original preserved in {backup}. Open in Excel and save to recalculate.')
