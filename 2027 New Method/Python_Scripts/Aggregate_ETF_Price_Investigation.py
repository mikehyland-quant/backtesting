"""Read V2 without changing it; produce a reproducible price-quality report."""
from pathlib import Path
from datetime import datetime, date
from statistics import mean
from math import isfinite
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import argparse

folder = Path(__file__).resolve().parent
parser = argparse.ArgumentParser()
parser.add_argument('--input', type=Path, default=folder/'Aggregate_ETF_Data_V2.xlsx')
parser.add_argument('--output', type=Path, default=folder/'Aggregate_ETF_Price_Investigation.xlsx')
args = parser.parse_args()
if args.input.resolve() == args.output.resolve():
    raise ValueError('Input and output must differ')
if args.output.exists():
    raise FileExistsError(args.output)

symbols = ['AGG','BBAG','BKAG','BND','IUSB','SCHZ','SPAB']
start, end = date(2017,1,3), date(2026,11,30)
match_limit, minor_limit, decimals = .0001, .01, 5

def num(x):
    return isinstance(x,(int,float)) and not isinstance(x,bool) and isfinite(x)

def avg(xs):
    return mean(xs) if xs else None

def changed(a,b):
    return num(a) and num(b) and round(abs(a-b),decimals)>0

def unchanged(a,b):
    return num(a) and num(b) and round(abs(a-b),decimals)==0

def classify(d, rounded=False):
    d = round(abs(d),decimals) if rounded else abs(d)
    return 'Match' if d<=match_limit else 'Minor Difference' if d<=minor_limit else 'Investigate'

source = load_workbook(args.input, read_only=True, data_only=True)
report = Workbook()
report.remove(report.active)

def sheet(name, headers):
    s=report.create_sheet(name); s.append(headers); return s

p=sheet('Precision Analysis',['ETF','Comparable closes','Original matches','Original minor','Original material','Rounded matches','Rounded minor','Rounded material','Material removed','Above 2 cents','Above 5 cents','Above 10 cents','Max absolute difference','Rounding decimals','Match limit','Minor limit'])
l=sheet('Liquidity Summary',['ETF','Active history days','Yahoo price days','Known volume days','Missing volume days','Zero volume days','Zero % of known volume','Longest zero run','Zero days IBKR changed','Zero days Yahoo changed','Positive volume IBKR unchanged','Positive volume Yahoo unchanged','Avg daily dollar volume','Dollar volume sample days','Internal missing price days'])
headers=['ETF','Date','IBKR close','Yahoo close','Yahoo volume','Yahoo open','Yahoo high','Yahoo low','IBKR minus Yahoo','Difference (bps)','Rounded abs difference','Previous date','Previous IBKR','Previous Yahoo','Previous volume','Next date','Next IBKR','Next Yahoo','Next volume','Yahoo split','Yahoo dividend','IBKR outside Yahoo range','IBKR changed','Yahoo changed','Investigation conclusion']
z=sheet('Zero Volume Detail',headers)
e=sheet('Price Exceptions',headers)
expected=['Date','IBKR Close','Yahoo Close','Yahoo Adj Close','Yahoo Dividends','Yahoo Stock Splits','Yahoo Volume','Yahoo Open','Yahoo High','Yahoo Low','Yahoo Capital Gains']
for symbol in symbols:
    s=source[symbol]; it=s.iter_rows(values_only=True)
    if list(next(it)[:11])!=expected: raise ValueError(f'Unexpected headers: {symbol}')
    rows=[]
    for raw in it:
        d=raw[0]
        if isinstance(d,datetime): d=d.date()
        if isinstance(d,date) and start<=d<=end: rows.append((d,*raw[1:11]))
    if not rows or any(a[0]>=b[0] for a,b in zip(rows,rows[1:])): raise ValueError(f'Invalid dates: {symbol}')
    active=[i for i,r in enumerate(rows) if num(r[1]) or num(r[2])]
    if not active: raise ValueError(f'No prices: {symbol}')
    rows=rows[active[0]:active[-1]+1]
    diffs=[]; zero=known=missing=run=longest=ic=yc=iu=yu=0; dollars=[]
    for i,r in enumerate(rows):
        d,b,c,adj,div,split,v,o,h,lo,cg=r
        prev=rows[i-1] if i else (None,)*11
        nxt=rows[i+1] if i+1<len(rows) else (None,)*11
        diff=b-c if num(b) and num(c) else None
        if diff is not None: diffs.append(diff)
        validvol=num(v) and v>=0
        known+=validvol; missing+=not validvol
        iszero=validvol and v==0
        run=run+1 if iszero else 0; longest=max(longest,run)
        bc=changed(b,prev[1]); cc=changed(c,prev[2])
        if iszero: zero+=1; ic+=bc; yc+=cc
        if validvol and v>0: iu+=unchanged(b,prev[1]); yu+=unchanged(c,prev[2])
        if validvol and num(c): dollars.append(v*c)
        detail=[symbol,d,b,c,v,o,h,lo,diff,diff/c*10000 if diff is not None and c else None,round(abs(diff),decimals) if diff is not None else None,prev[0],prev[1],prev[2],prev[6],nxt[0],nxt[1],nxt[2],nxt[6],split,div,('Yes' if round(b-h,decimals)>0 or round(lo-b,decimals)>0 else 'No') if all(num(x) for x in (b,h,lo)) else None,('Yes' if bc else 'No') if num(b) and num(prev[1]) else None,('Yes' if cc else 'No') if num(c) and num(prev[2]) else None,None]
        if iszero: z.append(detail)
        if diff is not None and classify(diff,True)=='Investigate': e.append(detail)
    old=[classify(x) for x in diffs]; new=[classify(x,True) for x in diffs]
    p.append([symbol,len(diffs),old.count('Match'),old.count('Minor Difference'),old.count('Investigate'),new.count('Match'),new.count('Minor Difference'),new.count('Investigate'),old.count('Investigate')-new.count('Investigate'),*[sum(round(abs(x),decimals)>t for x in diffs) for t in (.02,.05,.10)],max(map(abs,diffs),default=None),decimals,match_limit,minor_limit])
    l.append([symbol,len(rows),sum(num(r[2]) for r in rows),known,missing,zero,zero/known if known else None,longest,ic,yc,iu,yu,avg(dollars),len(dollars),sum(not num(r[1]) and not num(r[2]) for r in rows)])
    print(f'{symbol}: material {old.count("Investigate")} -> {new.count("Investigate")}; zero volume {zero}')
source.close()
for s in report:
    s.freeze_panes='C2' if s in (z,e) else 'B2'
    s.auto_filter.ref=s.dimensions
    s.row_dimensions[1].height=42
    for c in s[1]:
        c.fill=PatternFill('solid',fgColor='7030A0' if s in (z,e) else '008080'); c.font=Font(bold=True,color='FFFFFF'); c.alignment=Alignment(wrap_text=True,vertical='center')
        s.column_dimensions[c.column_letter].width= min(28,max(14,len(str(c.value))*0.7))
    s.column_dimensions['A'].width=12
    for row in s.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value,date): c.number_format='mm/dd/yyyy'
            elif isinstance(c.value,float): c.number_format='#,##0.000000'
            elif isinstance(c.value,int): c.number_format='#,##0'
    if s in (z,e):
        s.column_dimensions['Y'].width=42
        for row in s.iter_rows(min_row=2):
            row[9].number_format='0.00'
    if s==l:
        for row in s.iter_rows(min_row=2): row[6].number_format='0.00%'; row[12].number_format='#,##0.00'
report.save(args.output)
check=load_workbook(args.output,read_only=True)
assert check.sheetnames==['Precision Analysis','Liquidity Summary','Zero Volume Detail','Price Exceptions']
check.close()
print(f'Saved {args.output}')
