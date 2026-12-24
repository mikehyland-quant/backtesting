"""Formatting-only repair. Run with Python and openpyxl in Quickie."""
from pathlib import Path
from copy import copy, deepcopy
import argparse, zipfile
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import MultiCellRange
from openpyxl.formatting.formatting import ConditionalFormattingList

def style(src,dst):
    for k in ('font','fill','border','alignment','protection','number_format'):
        setattr(dst,k,copy(getattr(src,k)))

def layout(src,dst,limit,extend=False):
    dst.column_dimensions.clear()
    for k,d in src.column_dimensions.items():
        if d.min and d.min>limit: continue
        t=copy(d); t.parent=dst; t._style=None; style(d,t)
        if t.max: t.max=min(t.max,limit)
        dst.column_dimensions[k]=t
    if extend:
        for c in range(2,limit+1):
            d=dst.column_dimensions[get_column_letter(c)]; d.width=15; d.min=d.max=c
    for r,d in src.row_dimensions.items():
        t=copy(d); t.parent=dst; t._style=None; style(d,t); dst.row_dimensions[r]=t
    dst.sheet_format=copy(src.sheet_format)
    dst.sheet_view.zoomScale=src.sheet_view.zoomScale
    dst.sheet_view.showGridLines=src.sheet_view.showGridLines
    dst.freeze_panes=src.freeze_panes
    dst.conditional_formatting=ConditionalFormattingList()
    for cf in src.conditional_formatting:
        ranges=[]
        for r in cf.sqref.ranges:
            if r.min_col>limit: continue
            end=limit if extend and r.max_col>=src.max_column else min(r.max_col,limit)
            ranges.append(f'{get_column_letter(r.min_col)}{r.min_row}:{get_column_letter(end)}{r.max_row}')
        if ranges:
            for rule in src.conditional_formatting[cf]:
                new_rule=deepcopy(rule)
                if new_rule.dxfId is not None and new_rule.dxf is None:
                    new_rule.dxf=deepcopy(src.parent._differential_styles.styles[new_rule.dxfId])
                new_rule.dxfId=None
                dst.conditional_formatting.add(' '.join(ranges),new_rule)

def main(source,template,output):
    if output.exists(): raise FileExistsError(output)
    w=load_workbook(source); t=load_workbook(template)
    v=w['Validations']; tv=t['Validations']; symbols=[v.cell(1,c).value for c in range(2,v.max_column+1)]
    assert len(symbols)==16 and all(s in w for s in symbols)
    d=w['Column Descriptions']; td=t['Column Descriptions']; layout(td,d,4)
    for (r,c),cell in td._cells.items():
        if c<=4 and (cell.value is not None or cell.has_style): style(cell,d.cell(r,c))
    layout(tv,v,17,True)
    for r in range(1,33):
        for c in range(1,18): style(tv.cell(r,min(c,8)),v.cell(r,c))
    for r in range(29,33): v.cell(r,1).value=tv.cell(r,1).value
    for c,s in enumerate(symbols,2):
        ws=w[s]; first=v.cell(2,c).value
        start=next(r for r in range(2,ws.max_row+1) if ws.cell(r,1).value==first)
        if s in ('FOX','FOXA'):
            v.cell(28,c).value='Current FOX corporate regime; 60-trading-day seasoning.'
            v.cell(29,c).value=ws.cell(start-60,1).value
            v.cell(30,c).value=first; v.cell(31,c).value=60
            v.cell(32,c).value=sum(any(isinstance(ws.cell(r,k).value,(int,float)) and ws.cell(r,k).value!=0 for k in (10,11)) for r in range(start-60,start))
        elif s in ('BF A','BF B'):
            v.cell(28,c).value='Agreed historical eligibility cutoff; corporate action not documented.'
            v.cell(29,c).value=None; v.cell(30,c).value=first
            v.cell(31,c).value=None; v.cell(32,c).value=None
        else:
            v.cell(28,c).value='None'
            for r in range(29,33): v.cell(r,c).value=None
        a=t['AGG']; layout(a,ws,38)
        # Reuse target-workbook style IDs after copying each distinct template style once.
        cache={}
        for r in range(1,ws.max_row+1):
            for k in range(1,39):
                sc=a.cell(r,k); dc=ws.cell(r,k); key=sc.style_id
                if key not in cache: style(sc,dc); cache[key]=copy(dc._style)
                else: dc._style=cache[key]
        ws.auto_filter.ref=f'A1:AL{ws.max_row}'; ws.freeze_panes=None
        print('Formatted',s,flush=True)
    tmp=output.with_name(output.stem+'.partial.xlsx'); w.save(tmp)
    with zipfile.ZipFile(tmp) as z:
        assert z.testzip() is None
    check=load_workbook(tmp,read_only=True); assert check['Validations'].max_row>=32; assert check['Validations'].max_column==17; check.close()
    tmp.rename(output); print('Saved',output)

if __name__=='__main__':
    p=argparse.ArgumentParser(); p.add_argument('source',nargs='?',type=Path,default=Path('Corp_Std_CleanData.xlsx')); p.add_argument('template',nargs='?',type=Path,default=Path('FI_Agg_CleanData.xlsx')); p.add_argument('output',nargs='?',type=Path,default=Path('Corp_Std_CleanData_V3.xlsx')); a=p.parse_args(); main(a.source,a.template,a.output)
