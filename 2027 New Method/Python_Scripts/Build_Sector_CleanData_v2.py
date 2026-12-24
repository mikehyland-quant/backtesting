"""Local sector V3 -> CleanData converter. Requires openpyxl; Excel recalculates on open."""
import argparse, re, io, zipfile
from pathlib import Path
from datetime import datetime
from copy import copy
from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter
from openpyxl.workbook.properties import CalcProperties

FIDELITY = {'FCOM','FDIS','FENY','FNCL','FHLC','FIDU','FMAT','FSTA','FTEC','FUTY','FREL'}
CUTOFF = datetime(2026,11,30)
RAW = ['Date','IBKR Close','Yahoo Close','Yahoo Adj Close','Yahoo Dividends','Yahoo Stock Splits','Yahoo Volume','Yahoo Open','Yahoo High','Yahoo Low','Yahoo Capital Gains']

def build(source, template, output):
    src = load_workbook(source, read_only=True, data_only=True)
    wb = load_workbook(template)
    dash = wb['Validations']; old = [dash.cell(1,c).value for c in range(2,6)]
    symbols = [s.title for s in src if list(next(s.values))[:11] == RAW]
    if len(symbols)!=4: raise ValueError(f'Expected four sector symbols, found {symbols}')
    if any(s not in wb for s in old): raise ValueError('Template must contain four symbol tabs')
    data = {}; dates = set()
    for sym in symbols:
        rows = {}
        for r in src[sym].iter_rows(min_row=2,values_only=True):
            if isinstance(r[0],datetime) and r[0]<=CUTOFF:
                if r[0] in rows: raise ValueError(f'Duplicate date {sym} {r[0]}')
                rows[r[0]]=r; dates.add(r[0])
        data[sym]=rows
    dates=sorted(dates); end=len(dates)+1
    audit=list(src['Distribution Audit'].values)
    events={s:{} for s in symbols}
    for r in audit[1:]:
        if r[0] in events and isinstance(r[1],datetime):
            if r[1] in events[r[0]]: raise ValueError(f'Duplicate audit event {r[:2]}')
            events[r[0]][r[1]]=r
    seasoning={r[0]:r for r in src['Seasoning'].iter_rows(min_row=2,values_only=True) if r[0]}
    # Read the audit in normal mode to access its formatting and dimensions.
    if hasattr(source, 'seek'): source.seek(0)
    with_source = load_workbook(source, data_only=False)
    original = with_source['Distribution Audit']
    idx = wb.index(wb['Distribution Audit'])
    del wb['Distribution Audit']
    a = wb.create_sheet('Distribution Audit', idx)
    for row in original.iter_rows():
        for cell in row:
            dest = a.cell(cell.row, cell.column, cell.value)
            for attr in ('font', 'fill', 'border', 'alignment', 'protection', 'number_format'):
                setattr(dest, attr, copy(getattr(cell, attr)))
            if cell.comment: dest.comment = copy(cell.comment)
            if cell.hyperlink: dest.hyperlink = copy(cell.hyperlink)
    for key, dim in original.column_dimensions.items():
        target = a.column_dimensions[key]
        for attr in ('width', 'hidden', 'min', 'max', 'outlineLevel', 'collapsed', 'bestFit'):
            setattr(target, attr, getattr(dim, attr))
    for key, dim in original.row_dimensions.items():
        target = a.row_dimensions[key]
        for attr in ('height', 'hidden', 'outlineLevel', 'collapsed'):
            setattr(target, attr, getattr(dim, attr))
    for merged in original.merged_cells.ranges:
        a.merge_cells(str(merged))
    a.sheet_format = copy(original.sheet_format)
    a.sheet_view.showGridLines = original.sheet_view.showGridLines
    a.sheet_view.zoomScale = original.sheet_view.zoomScale
    a.auto_filter.ref = original.auto_filter.ref or a.dimensions
    with_source.close()
    if 'Manual Review' in wb: del wb['Manual Review']
    # Rename via temporary names to avoid collisions.
    for i,s in enumerate(old): wb[s].title=f'_template_{i}'
    review=wb.create_sheet('Manual Review'); review.append(['Symbol','Date','Row','Issue','Primary source','Yahoo / comparison','Override cell','Proposed value','Review comment'])
    for i,sym in enumerate(symbols):
        sh=wb[f'_template_{i}']; sh.title=sym; col=i+2; letter=get_column_letter(col)
        # Use the template formulas, not its historical overrides or comments.
        formulas={c:sh.cell(3,c).value for c in range(13,39) if sh.cell(3,c).data_type=='f' and c not in (18,25,32)}
        first_formulas={c:sh.cell(2,c).value for c in formulas if sh.cell(2,c).data_type=='f'}
        styles=[copy(sh.cell(3,c)._style) for c in range(1,39)]
        eligible=seasoning[sym][2] if sym in seasoning else min(data[sym])
        coverage=None
        if sym in FIDELITY:
            confirmed=[d for d,r in events[sym].items() if 'fidelity issuer' in str(r[8]).lower()]
            if not confirmed: raise ValueError(f'No Fidelity coverage boundary for {sym}')
            coverage=min(confirmed)
        for row,d in enumerate(dates,2):
            r=data[sym].get(d); ev=events[sym].get(d)
            for c in range(1,39):
                cell=sh.cell(row,c); cell.value=None; cell.comment=None; cell._style=copy(styles[c-1])
            sh.cell(row,1,d)
            if r:
                for c,v in zip((2,8,12,10,4,9,5,6,7,11),r[1:11]): sh.cell(row,c,v)
                # Non-Fidelity V3 audit sources are treated as the primary distribution history.
                # Fidelity history is unavailable before its first documented issuer event.
                if coverage is None or d>=coverage:
                    if ev: sh.cell(row,3,ev[4])
                    elif not (r[4] or r[10]): sh.cell(row,3,0)
            for c,f in (first_formulas if row==2 else formulas).items():
                origin=sh.cell(2 if row==2 else 3,c).coordinate
                sh.cell(row,c,Translator(f,origin=origin).translate_formula(sh.cell(row,c).coordinate))
            if not r or d<eligible: continue
            b,h=r[1],r[2]; y=(r[4] or 0)+(r[10] or 0); issuer=sh.cell(row,3).value
            def flag(issue,p,q,cell,proposal=None,note=None): review.append([sym,d,row,issue,p,q,cell,proposal,note])
            if coverage and d<coverage:
                # Apply blanket acceptance only when the audit does not contradict Yahoo.
                if ev and isinstance(ev[4],(int,float)) and abs(ev[4]-y)>0.0001:
                    flag('Fidelity distribution exception',ev[4],y,f'AF{row}',ev[4],str(ev[8]))
                elif isinstance(r[4],(int,float)) and isinstance(r[10],(int,float)):
                    sh.cell(row,32,f'=SUM(J{row}:K{row})'); sh.cell(row,33,'Yahoo distribution accepted. Issuer data unavailable.')
                else: flag('Missing Yahoo distribution data',None,y,f'AF{row}')
            elif issuer is None or abs(issuer-y)>=0.01:
                flag('Distribution discrepancy',issuer,y,f'AF{row}')
            if not isinstance(b,(int,float)) or not isinstance(h,(int,float)) or abs(b-h)>=0.01:
                flag('Price discrepancy',b,h,f'Y{row}')
            if r[5] != 0: flag('Split review',r[5],None,f'R{row}')
        if sh.max_row>end: sh.delete_rows(end+1,sh.max_row-end)
        sh.auto_filter.ref=f'A1:AL{end}'; sh.sheet_view.zoomScale=85
        # Update dashboard formulas in their existing columns; preserve absolute references.
        for rr in range(1,33):
            cell=dash.cell(rr,col)
            if cell.data_type=='f':
                cell.value=re.sub(r'\$2492\b',f'${end}',cell.value.replace(old[i],sym))
        dash.cell(1,col,sym); dash.cell(2,col,eligible)
        for rr in range(28,33): dash.cell(rr,col).value=None
        dash.cell(28,col,'See V3 Seasoning' if sym in seasoning else 'None')
        if sym in seasoning:
            for rr,v in zip(range(29,33),seasoning[sym][1:]): dash.cell(rr,col,v)
        al=copy(dash.cell(28,col).alignment); al.horizontal='center'; dash.cell(28,col).alignment=al
        print(f'  {sym}: {len(data[sym])} source rows; eligible {eligible.date()}; Fidelity coverage {coverage.date() if coverage else "n/a"}')
    # Preserve source seasoning notes and avoid stale template-specific limitations.
    if 'Seasoning' in wb: del wb['Seasoning']
    ss=wb.create_sheet('Seasoning'); [ss.append(r) for r in src['Seasoning'].values]
    for r in wb['README']:
        if r[0].value=='Known Limitations': r[1].value='See Distribution Audit and Manual Review. Non-Fidelity V3 primary distribution history assumed complete; verify source coverage. No new external verification.'
    for sh in wb: sh.freeze_panes=None
    review.auto_filter.ref=f'A1:I{review.max_row}'
    wb.calculation=CalcProperties(calcMode='auto',fullCalcOnLoad=True,forceFullCalc=True)
    output.parent.mkdir(parents=True,exist_ok=True)
    if output.exists(): raise FileExistsError(output)
    wb.save(output); src.close(); wb.close()
    with zipfile.ZipFile(output) as z:
        if z.testzip(): raise ValueError('Corrupt output ZIP')
    print(f'Saved {output}')

def main():
    p=argparse.ArgumentParser(); p.add_argument('source',type=Path); p.add_argument('template',type=Path); p.add_argument('output_dir',type=Path); a=p.parse_args()
    if a.source.suffix.lower()=='.zip':
        with zipfile.ZipFile(a.source) as z:
            for n in z.namelist():
                if re.fullmatch(r'Sector_.*_V3\.xlsx',Path(n).name):
                    build(io.BytesIO(z.read(n)),a.template,a.output_dir/(Path(n).stem.replace('_V3','_CleanData')+'.xlsx'))
    else:
        name=re.sub(r'_V3(?:\(\d+\))?$','_CleanData',a.source.stem)
        build(a.source,a.template,a.output_dir/(name+'.xlsx'))
if __name__=='__main__': main()
