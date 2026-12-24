"""Corporate V3 converter. pip install openpyxl. Run with source, FI_Agg template, output file."""
import argparse, re, zipfile
from pathlib import Path
from datetime import datetime
from copy import copy
from openpyxl import Workbook, load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter
from openpyxl.workbook.properties import CalcProperties
from openpyxl.cell import WriteOnlyCell

def numeric(v): return isinstance(v,(int,float)) and not isinstance(v,bool)
def build(source,template,output):
    if output.exists(): raise FileExistsError(output)
    src=load_workbook(source,read_only=True,data_only=True)
    tpl=load_workbook(template,read_only=True,data_only=False)
    sample=list(tpl['AGG'].iter_rows(max_row=3,values_only=True)); headers=sample[0][:38]
    dashboard=list(tpl['Validations'].values)[:28]
    symbols=[s.title for s in src if tuple(next(s.values))[:3]==('Date','IBKR Close','Yahoo Close')]
    starts={r[0]:r[2] for r in list(src['Seasoning'].values)[1:]}
    wb=Workbook(write_only=True); wb.calculation=CalcProperties(calcMode='auto',fullCalcOnLoad=True,forceFullCalc=True)
    def sheet(name,head,width=18):
        s=wb.create_sheet(name); s.sheet_view.zoomScale=85
        for i in range(1,len(head)+1): s.column_dimensions[get_column_letter(i)].width=width
        append(s,head,True); return s
    def append(s,values,header=False):
        from openpyxl.styles import Font, PatternFill
        cells=[]
        for v in values:
            c=WriteOnlyCell(s,value=v)
            if isinstance(v,datetime): c.number_format='mm/dd/yyyy'
            if header: c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='244062')
            cells.append(c)
        s.append(cells)
    readme=sheet('README',['Topic','Convention / source']); readme.column_dimensions['B'].width=110
    for r in list(src['README'].values)[1:]: append(readme,r)
    append(readme,['Conversion','60-day FOX/FOXA seasoning; BF dates retained. C blank: issuer coverage not established. AF preserves V3 research cash, including provisional amounts. Split events require review. Excel recalculates on open.'])
    audit=list(src['Distribution Audit'].values); a=sheet('Distribution Audit',audit[0]); a.auto_filter.ref=f'A1:G{len(audit)}'
    for r in audit[1:]: append(a,r)
    desc=list(tpl['Column Descriptions'].values); d=sheet('Column Descriptions',desc[0]); d.column_dimensions['B'].width=100
    for r in desc[1:]: append(d,r)
    dash=sheet('Validations',['Metric']+symbols); dash.column_dimensions['A'].width=43
    review=sheet('Conversion Review',['Symbol','Date','Row','Issue','Details']); review.column_dimensions['E'].width=90
    dates0=None; info={}; count=0
    for sym in symbols:
        rows=list(src[sym].values); assert len(rows[0])==25 and rows[0][20:22]==('Research Close','Research Cash Distribution'),sym
        data=rows[1:]; dates=[r[0] for r in data]; assert dates==sorted(set(dates)),sym
        if dates0 is None: dates0=dates
        assert dates==dates0,sym
        old=dates.index(starts[sym]); start=old-30 if sym in ('FOX','FOXA') else old
        info[sym]=(dates[start],start+2,len(data)+1)
        s=sheet(sym,headers); s.auto_filter.ref=f'A1:AL{len(data)+1}'; s.column_dimensions['Z'].width=65; s.column_dimensions['AG'].width=65; s.column_dimensions['AL'].width=65
        for i,r in enumerate(data):
            n=i+2; v=[None]*38
            for c,j in {1:0,2:1,4:5,5:7,6:8,7:9,8:2,9:6,10:4,11:10,12:3}.items(): v[c-1]=r[j]
            base=sample[1 if n==2 else 2]; origin=2 if n==2 else 3
            for c in range(13,39):
                f=base[c-1]
                if isinstance(f,str) and f.startswith('='):
                    l=get_column_letter(c); v[c-1]=Translator(f,origin=f'{l}{origin}').translate_formula(f'{l}{n}')
            if n>2 and not all(numeric(t) and t>0 for t in (data[i-1][2],data[i-1][3],r[2],r[3])): v[12:15]=[None,None,None]
            if i<start:
                v[34:37]=[None,None,False]; v[37]='Seasoning period.' if numeric(r[1]) or numeric(r[2]) else 'Pre-inception.'
            else:
                price,cash=r[20:22]; note='; '.join(str(t) for t in (r[19],r[24]) if t)
                if i<old:
                    if numeric(r[1]) and numeric(r[2]) and abs(r[1]-r[2])<=0.0100001: price=r[1]
                    if r[4]==0 and (r[10] is None or r[10]==0): cash=0
                    note='Newly eligible under 60-day rule; price and zero cash inferred from raw sources.'
                    append(review,[sym,r[0],n,'Newly eligible',note]); count+=1
                if numeric(price):
                    v[24]=f'=B{n}' if price==r[1] else f'=H{n}' if price==r[2] else price
                    v[25]='V3 research close retained. '+note if i>=old else note
                else: append(review,[sym,r[0],n,'Missing research close',note]); count+=1
                if numeric(cash): v[31]=cash; v[32]=(str(r[23] or 'Newly eligible zero cash')+'. '+note).strip()
                else: append(review,[sym,r[0],n,'Missing research cash',note]); count+=1
                if numeric(r[5]) and r[5]!=0:
                    append(review,[sym,r[0],n,'Split requires review',str(r[5])]); count+=1
                if r[23]=='Provisional master cash candidate': append(review,[sym,r[0],n,'Provisional cash',str(cash)]); count+=1
                v[37]=note or None
            append(s,v)
        print(sym, 'first eligible', dates[start].date(), 'row',start+2,flush=True)
    for rr in range(2,29):
        vals=[dashboard[rr-1][0]]
        for i,sym in enumerate(symbols,2):
            date,first,end=info[sym]; f=dashboard[rr-1][1]
            if rr==2: val=date
            elif rr==28: val='60-day seasoning' if sym in ('FOX','FOXA') else 'Agreed eligibility date' if sym in ('BF A','BF B') else 'None'
            elif isinstance(f,str) and f.startswith('='):
                val=re.sub(r"'?AGG'?(!)",lambda m:"'"+sym+"'!",f); val=re.sub(r'\bB(?=\$?\d)',get_column_letter(i),val); val=val.replace('2492',str(end))
            else: val=None
            vals.append(val)
        append(dash,vals)
    review.auto_filter.ref=f'A1:E{count+1}'
    tmp=output.with_name(output.stem+'.partial.xlsx'); wb.save(tmp)
    with zipfile.ZipFile(tmp) as z:
        if z.testzip(): raise ValueError('Corrupt output')
    check=load_workbook(tmp,read_only=True); assert all(s in check.sheetnames for s in symbols); check.close(); tmp.rename(output)
    src.close(); tpl.close(); print('Saved',output)
if __name__=='__main__':
    p=argparse.ArgumentParser(); p.add_argument('source',type=Path); p.add_argument('template',type=Path); p.add_argument('output',type=Path); a=p.parse_args(); build(a.source,a.template,a.output)
