"""Run in V3_Master_Data. Read seasoned V3 files from OLD/old; write same names beside script.
Requires openpyxl. No changes to raw A:K or research U:Y values.
"""
from pathlib import Path
from datetime import datetime, date
from collections import Counter
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import FormulaRule
from openpyxl.formatting.formatting import ConditionalFormattingList
import argparse
ROOT=Path(__file__).resolve().parent
HEAD=['Date','IBKR Close','Yahoo Close','Yahoo Adj Close','Yahoo Dividends','Yahoo Stock Splits','Yahoo Volume','Yahoo Open','Yahoo High','Yahoo Low','Yahoo Capital Gains','Close Difference','Close Difference (bps)','Price Validation','Implied Dividend','Dividend Difference','Dividend Validation','Split Validation','Data Quality Status','Comments','Research Close','Research Cash Distribution','Research Price Source','Research Distribution Source','Research Notes']
OLDHEAD=HEAD[:21]+['Research Dividend','Price Source','Dividend Source','Research Data Note']
AUD=['ETF','Ex-date','Yahoo dividends','Yahoo capital gains','Research cash distribution','Difference','Database original','Split factor','Source','Source status','Review','Seasoning eligibility']
ALIASES={'Yahoo dividend':'Yahoo dividends','Yahoo gains':'Yahoo capital gains','Research cash':'Research cash distribution','Original amount':'Database original','Factor':'Split factor','Status':'Source status'}
SEASON={'BBAG':date(2023,6,12),'BKAG':date(2020,9,1),'XLC':date(2018,10,25)}
def num(v): return isinstance(v,(int,float)) and not isinstance(v,bool)
def day(v): return v.date() if isinstance(v,datetime) else v
def header(s):
    for c in s[1]:
        c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='365F91')
    s.freeze_panes='A2'
def snapshot(s):
    return [(tuple(r[:11]),tuple(r[20:25])) for r in s.iter_rows(min_row=2,max_col=25,values_only=True)]
def fix(src,dst):
    w=load_workbook(src); assets=[]; originals={}; summary=[]
    for s in w:
        if s['A1'].value!='Date' or s['U1'].value!='Research Close': continue
        h=[s.cell(1,c).value for c in range(1,26)]
        if h not in (HEAD,OLDHEAD): raise ValueError(f'{s.title}: unexpected headers {h}')
        assets.append(s.title); originals[s.title]=snapshot(s)
        rows=[r for r in range(2,s.max_row+1) if isinstance(s.cell(r,1).value,(date,datetime))]
        first=next(r for r in rows if num(s.cell(r,21).value)); start=day(s.cell(first,1).value)
        if s.title in SEASON and start!=SEASON[s.title]: raise ValueError(f'{s.title}: unseasoned source; run seasoning script first')
        if any(s.cell(r,c).value is not None for r in rows if r<first for c in range(21,26)): raise ValueError(f'{s.title}: pre-eligibility research values')
        for c,v in enumerate(HEAD,1): s.cell(1,c,v)
        # Common static validation calculation, using the Aggregate V3 definitions.
        prev=None; statuses=Counter(); events=0; total=0.; fallback=0; prices=0
        for r in rows:
            b,c,d,e,f=[s.cell(r,k).value for k in range(2,7)]
            diff=b-c if num(b) and num(c) else None
            bps=diff/c*10000 if diff is not None and c else None
            n='No Data' if not num(b) and not num(c) else 'Single Source' if diff is None else 'Match' if round(abs(diff),5)<=.0001 else 'Minor Difference' if round(abs(diff),5)<=.01 else 'Investigate'
            implied=prev[0]-c*prev[1]/d if prev and all(num(v) for v in (*prev,c,d)) and d else None
            dd=e-implied if num(e) and implied is not None else None
            q='Not Tested' if dd is None else 'Match' if abs(dd)<=.0001 else 'Minor Difference' if abs(dd)<=.001 else 'Investigate'
            split='No Data' if not num(f) else 'No Split' if f==0 else 'Review Split'
            status='No Data' if n=='No Data' else 'Investigate' if n=='Investigate' or q=='Investigate' or split=='Review Split' else 'Single Source' if n=='Single Source' else 'Provisional' if n=='Minor Difference' or q in ('Minor Difference','Not Tested') or split=='No Data' else 'Pass'
            for k,v in enumerate([diff,bps,n,implied,dd,q,split,status],12): s.cell(r,k).value=v
            prev=(c,d); statuses[status]+=1
            if num(s.cell(r,21).value):
                prices+=1; fallback+=s.cell(r,23).value=='Yahoo'; cash=s.cell(r,22).value
                if num(cash): total+=cash; events+=cash!=0
        # Replace old per-asset summary with identical static summary for all assets.
        for r in range(1,s.max_row+1):
            for k in range(27,29): s.cell(r,k).value=None
        metrics=[('Validation Metric','Result'),('First eligible research date',start),('Research prices',prices),('Yahoo fallback prices',fallback),('Research distribution events',events),('Research cash total',total)]+[(k,statuses[k]) for k in ['Pass','Provisional','Single Source','Investigate','No Data']]
        for r,(a,b) in enumerate(metrics,1): s.cell(r,27,a);s.cell(r,28,b)
        s.column_dimensions['AA'].width=35;s.column_dimensions['AB'].width=20
        s['AB2'].number_format='mm/dd/yyyy';s['AB6'].number_format='0.000000'
        summary.append([s.title,start,prices,fallback,events,total,*[statuses[k] for k in ['Pass','Provisional','Single Source','Investigate','No Data']]])
    if len(assets) not in (4,7): raise ValueError(f'Unexpected asset count {len(assets)}')
    a=w['Distribution Audit']; old=list(a.values); names=[ALIASES.get(v,v) for v in old[0]]
    if len(set(names))!=len(names) or any(v not in AUD for v in names): raise ValueError(f'Unknown audit schema: {names}')
    records=[]
    for row in old[1:]:
        rec=dict(zip(names,row)); vals=[rec.get(k) for k in AUD]
        if isinstance(vals[1],str): vals[1]=date.fromisoformat(vals[1][:10])
        records.append(vals)
    del w['Distribution Audit'];a=w.create_sheet('Distribution Audit');a.append(AUD)
    for row in records: a.append(row)
    header(a);a.auto_filter.ref=a.dimensions
    for i in range(1,13): a.column_dimensions[get_column_letter(i)].width=24 if i!=9 else 55
    for row in a.iter_rows(min_row=2): row[1].number_format='mm/dd/yyyy'
    # Preserve old notes verbatim, explicitly marked historical (not current totals).
    notes=[]
    for name in ('README','V3 Notes'):
        if name in w:
            notes.append([f'Historical {name} (original; totals may predate seasoning)']);notes.extend(list(w[name].values));del w[name]
    r=w.create_sheet('README');r.append(['Item','Description']);r.append(['Version','V3 — standardized seasoned master']);r.append(['Validation','Static values; Aggregate V3 validation definitions']);r.append(['Research','U:Y unchanged; 90 trading day seasoning after inception or material strategy change']);r.append(['Audit','Original audit amounts retained, including excluded distributions']);r.append(['Historical notes','Preserved below for provenance; use Validation Summary for current totals'])
    for row in notes:r.append(row)
    header(r);r.column_dimensions['A'].width=38;r.column_dimensions['B'].width=100
    if 'Seasoning' not in w:
        s=w.create_sheet('Seasoning');s.append(['ETF','Seasoning start','First eligible date','Trading days excluded','Nonzero distributions removed from research columns'])
    header(w['Seasoning'])
    if 'Validation Summary' in w:del w['Validation Summary']
    s=w.create_sheet('Validation Summary');s.append(['ETF','First eligible date','Research prices','Yahoo fallback','Research events','Research cash total','Pass','Provisional','Single Source','Investigate','No Data'])
    for row in summary:s.append(row)
    header(s)
    for i in range(1,12):s.column_dimensions[get_column_letter(i)].width=23
    w._sheets=[w[n] for n in ['README','Distribution Audit','Seasoning','Validation Summary']+assets]
    tmp=dst.with_suffix('.tmp.xlsx');w.save(tmp);w.close()
    check=load_workbook(tmp,read_only=True)
    try:
        for sym in assets:
            assert snapshot(check[sym])==originals[sym],f'{sym}: raw or research data changed'
            assert list(next(check[sym].values))[:25]==HEAD
    finally:check.close()
    tmp.replace(dst);print(f'Saved {dst.name}: {len(assets)} ETFs; raw/research values verified',flush=True)
if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('--file');args=p.parse_args()
    old=next((p for p in ROOT.iterdir() if p.is_dir() and p.name.lower()=='old'),None)
    if old is None:raise SystemExit('OLD directory not found beside script')
    sources=sorted(old.glob('*_V3.xlsx'))
    if args.file:sources=[s for s in sources if s.name==args.file]
    if not sources:raise SystemExit('No matching V3 files in OLD')
    for src in sources:fix(src,ROOT/src.name)
