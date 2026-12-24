from pathlib import Path
from datetime import datetime
from math import log
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
import sys

folder = Path(__file__).resolve().parent
source = Path(sys.argv[1]) if len(sys.argv)>1 else folder/'Aggregate_ETF_Data_V2.xlsx'
output = folder/'Aggregate_ETF_Split_Investigation.xlsx'
if output.exists():
    raise FileExistsError(output)
wb = load_workbook(source, read_only=True, data_only=True)
result = Workbook()
result.remove(result.active)
summary = result.create_sheet('Split Summary')
summary.append(['ETF','Split date','New shares / old shares','IBKR prior','IBKR split day','Yahoo prior','Yahoo split day','Research price return','Research cash total return','Official confirmation','Source'])
prices = result.create_sheet('Price Windows')
prices.append(['ETF','Split date','Date','Trading day offset','IBKR close','Yahoo close','Yahoo adjusted close','Cash dividend','Capital gains','Volume','Research close','Price source','IBKR log return','Yahoo log return','Research log price return','Research log cash total return'])
divs = result.create_sheet('Dividend Windows')
divs.append(['ETF','Split date','Ex-date','Period','Yahoo cash dividend','Issuer actual dividend','Expected current basis','Yahoo minus expected','Source','Status'])
notes = result.create_sheet('Notes')
for line in ['Source: '+str(source), 'V2 is read only. No price or dividend adjustments are applied.', 'Returns use consecutive calendar rows in V2; missing prices or distributions produce blanks.', 'Cash total return = ln((close + cash dividend)/previous close); capital gains excluded and shown separately.', 'Issuer comparisons assume actual historical share basis; only independently sourced amounts are populated.', 'A continuous split-day price is evidence, not proof, of consistent historical share basis.']:
    notes.append([line])
refs={'BBAG':('2021-04-12',.5,'https://am.jpmorgan.com/us/en/asset-management/institutional/about-us/media/press-releases/jp-morgan-asset-management-announces-etf-share-splits/'), 'SCHZ':('2024-10-11',2,'https://infomemo.theocc.com/infomemos?number=55284')}
issuer={('SCHZ','2024-07-01'):.0956,('SCHZ','2024-08-01'):.1503,('SCHZ','2024-09-03'):.1607,('SCHZ','2024-10-01'):.1399,('SCHZ','2024-11-01'):.0807}
# July amount not independently established in the retrieved excerpt.
issuer.pop(('SCHZ','2024-07-01'))
def num(x): return isinstance(x,(int,float)) and not isinstance(x,bool)
def close(r): return r[1] if num(r[1]) else r[2] if num(r[2]) else None
def ret(a,b,d=0): return log((b+d)/a) if all(num(x) for x in (a,b,d)) and a>0 and b+d>0 else None
for symbol in ['AGG','BBAG','BKAG','BND','IUSB','SCHZ','SPAB']:
    rows=[r for r in wb[symbol].values if isinstance(r[0],datetime)]
    for i,r in enumerate(rows):
        if not num(r[5]) or r[5]==0: continue
        date=r[0]; ratio=r[5]; prev=rows[i-1] if i else (None,)*11
        official=refs.get(symbol); confirmed=bool(official and official[:2]==(date.strftime('%Y-%m-%d'),ratio))
        summary.append([symbol,date,ratio,prev[1],r[1],prev[2],r[2],ret(close(prev),close(r)),ret(close(prev),close(r),r[4]),'Confirmed' if confirmed else 'Pending',official[2] if official else None])
        for j in range(max(0,i-10),min(len(rows),i+11)):
            x=rows[j]; p=rows[j-1] if j else (None,)*11
            prices.append([symbol,date,x[0],j-i,x[1],x[2],x[3],x[4],x[10],x[6],close(x),'IBKR' if num(x[1]) else 'Yahoo' if num(x[2]) else None,ret(p[1],x[1]),ret(p[2],x[2]),ret(close(p),close(x)),ret(close(p),close(x),x[4])])
        events=[x for x in rows if num(x[4]) and x[4]!=0]
        for x in [x for x in events if x[0]<date][-6:]+[x for x in events if x[0]>=date][:6]:
            actual=issuer.get((symbol,x[0].strftime('%Y-%m-%d'))); expected=actual/(ratio if x[0]<date else 1) if actual is not None else None
            diff=x[4]-expected if expected is not None else None
            divs.append([symbol,date,x[0],'Before' if x[0]<date else 'After',x[4],actual,expected,diff,'https://www.schwabassetmanagement.com/products/schz' if actual is not None else None,'Within $0.0005' if diff is not None and abs(diff)<=.0005 else 'Review' if diff is not None else 'Pending issuer data'])
        print(symbol,date.date(),ratio, 'Yahoo split-day return:',ret(prev[2],r[2]))
wb.close()
for ws in result:
    ws.freeze_panes='A2'
    if ws!=notes: ws.auto_filter.ref=ws.dimensions
    for c in ws[1]: c.fill=PatternFill('solid',fgColor='17365D'); c.font=Font(color='FFFFFF',bold=True)
    for col in ws.columns:
        letter=col[0].column_letter
        ws.column_dimensions[letter].width=min(65,max(14,max(len(str(c.value or '')) for c in col)+2))
        for c in col[1:]:
            if isinstance(c.value,datetime): c.number_format='yyyy-mm-dd'
            elif isinstance(c.value,float): c.number_format='0.000000'
            if 'return' in str(col[0].value).lower() and num(c.value): c.number_format='0.0000%'
result.save(output)
print('Saved',output)
