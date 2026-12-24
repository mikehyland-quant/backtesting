"""Convert Liberty V3 to the corporate CleanData layout. Requires openpyxl."""
from pathlib import Path
from datetime import datetime
from copy import copy
import argparse, re, zipfile
from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.properties import CalcProperties
from openpyxl.formatting.formatting import ConditionalFormattingList

def num(v): return isinstance(v,(int,float)) and not isinstance(v,bool)
def main(source,template,output):
    if output.exists(): raise FileExistsError(output)
    src=load_workbook(source,read_only=True,data_only=True)
    w=load_workbook(template)
    sample=w['GOOG']; dash=w['Validations']
    starts={r[0]:(r[2],r[3],r[5]) for r in list(src['Seasoning'].values)[1:] if r[0]}
    symbols=list(starts); data={}
    for sym in symbols:
        rows=iter(src[sym].values); head=next(rows)
        assert head[:3]==('Date','IBKR Close','Yahoo Close') and head[20:22]==('Research Close','Research Cash Distribution'),sym
        records=[r for r in rows if isinstance(r[0],datetime)]
        assert len(records)==len({r[0] for r in records}),sym
        data[sym]={r[0]:r for r in records}
    dates=[r[0] for r in sample.iter_rows(min_row=2,max_col=1,values_only=True) if isinstance(r[0],datetime)]
    if len(dates)!=2491 or dates!=sorted(set(dates)) or dates[0]!=datetime(2017,1,3) or dates[-1]!=datetime(2026,11,30):
        raise ValueError('Template GOOG calendar must contain 2491 unique ordered dates from 2017-01-03 through 2026-11-30.')
    for sym in symbols:
        extra=set(data[sym])-set(dates)
        if extra: print(f'{sym}: excluding {len(extra)} non-calendar source dates',flush=True)
    formulas={c:sample.cell(3,c).value for c in range(13,39) if sample.cell(3,c).data_type=='f'}
    styles={c:copy(sample.cell(3,c)._style) for c in range(1,39)}
    dashboard=[dash.cell(r,2).value for r in range(1,33)]
    old_sheets=list(w.sheetnames)
    for name in ('README','Distribution Audit'):
        ws=w[name]; ws.delete_rows(1,ws.max_row)
        for row in src[name].values: ws.append(row)
        if name=='Distribution Audit': ws.auto_filter.ref=f'A1:G{ws.max_row}'
    w['README'].append(['Conversion','Liberty V3 eligibility retained provisionally. Corp_Std GOOG master trading calendar; missing observations not fabricated. C blank pending issuer verification. AF retains provisional V3 cash. Material price differences require review.'])
    review=w['Conversion Review'] if 'Conversion Review' in w else w.create_sheet('Conversion Review')
    review.delete_rows(1,review.max_row); review.append(['Symbol','Date','Row','Issue','Details'])
    def issue(sym,date,n,kind,note): review.append([sym,date,n,kind,note])
    for idx,sym in enumerate(symbols,2):
        s=w.copy_worksheet(sample); s.title=sym
        s.delete_rows(2,s.max_row-1); s.freeze_panes=None; s.sheet_view.zoomScale=85
        start,end,rationale=starts[sym]; first=next(i for i,d in enumerate(dates,2) if d>=start); last=max(i for i,d in enumerate(dates,2) if d<=end)
        for n,date in enumerate(dates,2):
            r=data[sym].get(date); v={1:date}
            if r:
                for c,j in {2:1,4:5,5:7,6:8,7:9,8:2,9:6,10:4,11:10,12:3}.items(): v[c]=r[j]
            for c,f in formulas.items(): v[c]=Translator(f,origin=f'{L(c)}3').translate_formula(f'{L(c)}{n}')
            prev=data[sym].get(dates[n-3]) if n>2 else None
            if not r or not prev or not all(num(t) and t>0 for t in (r[2],r[3],prev[2],prev[3])):
                v.update({13:None,14:None,15:'No Data'})
            v[23]=f'=IF(T{n}="No Data","Not Valid",IF(T{n}<>"IBKR & Yahoo","Only One Source",IF(ABS(U{n})<0.0001,"Valid",IF(ABS(U{n})<=0.0100001,"Minor Difference","Major Difference"))))'
            if not start<=date<=end:
                v.update({35:None,36:None,37:False,38:'Outside source coverage.' if not r else 'Excluded by V3 eligibility.'})
            elif not r:
                v.update({35:None,36:None,37:False,38:'Missing source observation.'}); issue(sym,date,n,'Missing date','No source row')
            else:
                b,h=r[1],r[2]; cash=r[21]
                if not(num(b) and num(h) and b>0 and h>0 and abs(b-h)<=0.0100001):
                    issue(sym,date,n,'Price review',f'IBKR={b}; Yahoo={h}; V3={r[20]}')
                if num(cash):
                    v[32]=cash; v[33]='V3 research cash retained provisionally; issuer confirmation pending.'
                else: issue(sym,date,n,'Missing cash',str(r[23]))
                if num(r[5]) and r[5]!=0: issue(sym,date,n,'Split review',str(r[5]))
                if num(cash) and cash!=0: issue(sym,date,n,'Distribution review',f'V3={cash}; Yahoo={r[4]}')
            for c in range(1,39):
                cell=s.cell(n,c); cell.value=v.get(c); cell._style=styles[c]
            s.cell(n,1).number_format='mm/dd/yyyy'
            for c in (3,32,35,36): s.cell(n,c).number_format='0.000000'
        s.auto_filter.ref=f'A1:AL{len(dates)+1}'
        dash.cell(1,idx,sym)
        for rr in range(2,33):
            f=dashboard[rr-1]; val=None
            if rr==2: val=start
            elif rr==28: val='V3 eligibility retained; corporate action review pending.'
            elif rr==30: val=start
            elif isinstance(f,str) and f.startswith('='):
                val=f.replace("'BF A'!",f"'{sym}'!"); val=re.sub(r'\bB(?=\$?\d)',L(idx),val); val=val.replace('2492',str(len(dates)+1))
            dash.cell(rr,idx).value=val
        print(sym,first,last,flush=True)
    for name in old_sheets:
        if name not in ('README','Distribution Audit','Column Descriptions','Validations','Conversion Review'): del w[name]
    dash.delete_cols(len(symbols)+2,max(0,dash.max_column-len(symbols)-1))
    cf=ConditionalFormattingList()
    for entry in dash.conditional_formatting:
        ranges=[]
        for rg in entry.sqref.ranges:
            if rg.min_col<=len(symbols)+1: ranges.append(f'{L(rg.min_col)}{rg.min_row}:{L(min(rg.max_col,len(symbols)+1))}{rg.max_row}')
        if ranges:
            for rule in dash.conditional_formatting[entry]: cf.add(' '.join(ranges),copy(rule))
    dash.conditional_formatting=cf
    review.auto_filter.ref=f'A1:E{review.max_row}'
    w.calculation=CalcProperties(calcMode='auto',fullCalcOnLoad=True,forceFullCalc=True)
    tmp=output.with_name(output.stem+'.partial.xlsx'); w.save(tmp)
    with zipfile.ZipFile(tmp) as z: assert z.testzip() is None
    check=load_workbook(tmp,read_only=True); assert all(s in check.sheetnames for s in symbols)
    for sym in symbols:
        actual=[r[0] for r in check[sym].iter_rows(min_row=2,max_col=1,values_only=True)]
        if actual!=dates: raise ValueError(f'{sym}: output calendar mismatch')
    check.close(); tmp.rename(output)
    print('Saved',output)
if __name__=='__main__':
    p=argparse.ArgumentParser(); p.add_argument('source',nargs='?',type=Path,default=Path('Corp_Liberty_V3.xlsx')); p.add_argument('template',nargs='?',type=Path,default=Path('Corp_Std_CleanData.xlsx')); p.add_argument('output',nargs='?',type=Path,default=Path('Corp_Liberty_CleanData.xlsx')); a=p.parse_args(); main(a.source,a.template,a.output)
