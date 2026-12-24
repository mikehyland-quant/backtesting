"""Generate all V4 workbooks from standardized V3 inputs. Run in V4 output directory."""
from pathlib import Path
from itertools import combinations
import argparse
import warnings
import numpy as np
import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill
from openpyxl.formatting.rule import FormulaRule, ColorScaleRule
from openpyxl.utils import get_column_letter
from statsmodels.tsa.stattools import coint

ROOT = Path(__file__).resolve().parent
END = '2026-11-30'
MIN_OBS = 120
PERIODS = [('2017–2026','2017-01-03',END),('Full_History','2018-01-01',END),
 ('Recent_3Y','2024-01-01',END),('Recent_2Y','2025-01-01',END),('Recent_1Y','2026-01-01',END),
 ('Historical_2018_2020','2018-01-01','2020-12-31'),('Historical_2021_2023','2021-01-01','2023-12-31'),('Historical_2024_2026','2024-01-01',END)]
SECTORS = {'Utilities':'XLU VPU FUTY IDU','Technology':'XLK FTEC IYW VGT','Financials':'XLF FNCL IYF VFH','Health_Care':'XLV FHLC IYH VHT','Discretionary':'XLY FDIS IYC VCR','Staples':'XLP FSTA IYK VDC','Industrials':'XLI FIDU IYJ VIS','Energy':'XLE FENY VDE IYE','Materials':'XLB FMAT IYM VAW','Real_Estate':'XLRE FREL VNQ IYR','Communications':'XLC FCOM IYZ VOX'}
SECTORS['Aggregate'] = 'AGG BBAG BKAG BND IUSB SCHZ SPAB'
V3_ROOT = ROOT.parent / 'V3_Master_Data'
FIELDS = ['IBKR Close','Yahoo Close','Research Close','Research Cash Distribution','Yahoo Volume','Research Price Source','Research Distribution Source','Close Difference','Yahoo Dividends','Research Notes','Data Quality Status','Yahoo Stock Splits','Yahoo Capital Gains']

def clean(v):
    if pd.isna(v): return None
    if isinstance(v, pd.Timestamp): return v.to_pydatetime()
    if isinstance(v,np.generic): return v.item()
    return v

def sheet(w,name,widths,freeze='B2'):
    s=w.create_sheet(name); s.freeze_panes=freeze
    for i,width in enumerate(widths,1): s.column_dimensions[get_column_letter(i)].width=width
    return s

def append(s,values,header=False,formats=None):
    row=[]
    for i,v in enumerate(values):
        v=clean(v)
        if header or (formats and i in formats and v is not None):
            c=WriteOnlyCell(s,value=v)
            if header:
                c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='365F91')
            if formats and i in formats: c.number_format=formats[i]
            row.append(c)
        else: row.append(v)
    s.append(row)

def load_assets(path,symbols):
    w=load_workbook(path,read_only=True,data_only=True); assets={}
    try:
        for sym in symbols:
            rows=w[sym].values; headers=next(rows)
            d=pd.DataFrame(rows,columns=headers).set_index('Date'); d.index=pd.to_datetime(d.index)
            # Recompute raw price differences rather than relying on Excel formula caches.
            d['Close Difference']=pd.to_numeric(d['IBKR Close'])-pd.to_numeric(d['Yahoo Close'])
            expected={'BBAG':'2023-06-12','BKAG':'2020-09-01','XLC':'2018-10-25'}
            if d['Research Close'].first_valid_index()!=pd.Timestamp(expected.get(sym,'2017-01-03')):
                raise ValueError(f'{sym}: source is not correctly seasoned')
            d=d.loc['2017-01-03':END,FIELDS].copy()
            if d.index.has_duplicates or not d.index.is_monotonic_increasing: raise ValueError(f'{sym}: invalid dates')
            for col in FIELDS[:5]+[FIELDS[7],FIELDS[8],FIELDS[11],FIELDS[12]]:
                d[col]=pd.to_numeric(d[col],errors='raise')
            p=d['Research Close']; cash=d['Research Cash Distribution']
            if (p.dropna()<=0).any() or ((p+cash).dropna()<=0).any(): raise ValueError(f'{sym}: invalid price or cash')
            if p.loc[p.first_valid_index():].isna().any() or cash[p.notna()].isna().any(): raise ValueError(f'{sym}: missing eligible research data')
            if d.loc[p.isna(), ['Research Cash Distribution','Research Price Source','Research Distribution Source','Research Notes']].notna().any().any(): raise ValueError(f'{sym}: excluded research cells not blank')
            d['Return']=np.log((p+cash)/p.shift(1)); assets[sym]=d
        if any(not d.index.equals(next(iter(assets.values())).index) for d in assets.values()): raise ValueError('Calendar mismatch')
        notes=list(w['README'].values); audit=list(w['Distribution Audit'].values)
        if 'Seasoning' in w.sheetnames: notes += [('Seasoning records',)] + list(w['Seasoning'].values)
    finally: w.close()
    return assets,notes,audit

def stats(a,b):
    out=[]
    for label,start,end in PERIODS:
        p=pd.concat([a['Research Close'],b['Research Close']],axis=1).loc[start:end]; p.columns=['a','b']
        r=pd.concat([a['Return'],b['Return']],axis=1).loc[start:end]; r.columns=['a','b']; r.iloc[:1]=np.nan
        # Require both assets eligible on current and previous dates.
        valid=p.notna().all(axis=1); r=r.loc[valid & valid.shift(1,fill_value=False)].dropna()
        q=p.dropna(); corr=r.corr().iloc[0,1] if len(r)>=MIN_OBS else np.nan
        t=pv=np.nan; status='OK'
        if len(q)<MIN_OBS: status='Insufficient history'
        elif not valid.loc[q.index[0]:q.index[-1]].all(): status='Internal gap: EG not run'
        else:
            try:
                with warnings.catch_warnings(record=True) as caught:
                    t,pv,_=coint(np.log(q.a),np.log(q.b),trend='c',autolag='aic')
                if not np.isfinite(t): t=pv=np.nan; status='Degenerate EG fit'
                elif caught: status='EG warning: '+str(caught[0].message)
            except (ValueError,np.linalg.LinAlgError) as e: status='EG failed: '+str(e)
        out.append([label,start,end,len(q),len(r),corr,t,pv,status])
    return out

def summary(w,name,results,idx,low_best=False):
    s=sheet(w,name,[23]+[24]*8+[16]*3)
    append(s,['Pair']+[p[0] for p in PERIODS]+['Average','Best','Worst'],True)
    s.conditional_formatting.add(f'B2:L{len(results)+1}', ColorScaleRule(start_type='min',start_color='63BE7B' if low_best else 'F8696B',mid_type='percentile',mid_value=50,mid_color='FFEB84',end_type='max',end_color='F8696B' if low_best else '63BE7B'))
    matrix=[]
    for pair,st in results.items():
        vals=[r[idx] for r in st]; matrix.append(vals); v=[x for x in vals if np.isfinite(x)]
        append(s,[pair]+vals+([np.mean(v),min(v) if low_best else max(v),max(v) if low_best else min(v)] if v else [None]*3),formats={i:'0.0000' for i in range(1,12)})
    for label,fn in [('Average',np.mean),('Best',np.min if low_best else np.max),('Worst',np.max if low_best else np.min)]:
        append(s,[label]+[fn(v) if len(v) else None for v in (np.array(c)[np.isfinite(c)] for c in zip(*matrix))],formats={i:'0.0000' for i in range(1,9)})

def generate(sector):
    stem='Aggregate_ETF_Data' if sector=='Aggregate' else f'Sector_{sector}'
    source=V3_ROOT/f'{stem}_V3.xlsx'; target=ROOT/f'{stem}_V4.xlsx'; temp=target.with_suffix('.tmp.xlsx')
    if not source.exists(): raise FileNotFoundError(source)
    assets,notes,audit=load_assets(source,SECTORS[sector].split()); dates=next(iter(assets.values())).index
    order=sorted(assets,key=lambda s: assets[s]['Research Close'].dropna().tail(20).median())
    pairs=list(combinations(order,2)); results={}
    for a,b in pairs:
        print(f'  Calculating {a}_{b}',flush=True); results[f'{a}_{b}']=stats(assets[a],assets[b])
    w=Workbook(write_only=True)
    s=sheet(w,'README',[32,110], 'A2'); append(s,['Topic','Convention / source'],True)
    for row in [('Source',source.name),('Scope',f'{sector}: {len(pairs)} pairs, {len(dates)} calendar rows'),('Orientation','Fixed ascending median of last 20 eligible closes; not dynamically switched.'),('Returns','ln((close + cash distribution)/previous close); no reinvestment in price series.'),('Package','Sym1 log return minus Sym2 log return.'),('Statistics','Static Python values; minimum 120 observations; EG log prices, intercept, AIC; I(1) not independently tested.'),('Periods','Recent_3Y duplicates Historical_2024_2026 intentionally; Full_History starts 2018.'),('Seasoning','First 90 trading days after inception or material strategy change excluded where applicable; V3 research columns control eligibility.'),('Missing data','No fill; first return in each statistical period excluded; internal gaps prevent EG.'),('Limitations','V3 source qualifications retained; no new verification of passive management, dividends or splits.'),('Liquidity','Yahoo reported volume times research close; borrow and bid-ask not supplied.'),('Daily values','Static numeric results; rerun script if V3 changes.')]: append(s,row)
    for row in notes: append(s,row)
    s=sheet(w,'Calendar',[16]); append(s,['Date'],True)
    for d in dates: append(s,[d],formats={0:'mm/dd/yyyy'})
    summary(w,'Correlation',results,5); summary(w,'Cointegration',results,7,True)
    s=sheet(w,'Data Quality',[12,15,42,18,18,18,18,75]); append(s,['ETF','Date','Issue','IBKR close','Yahoo close','Research close','Research cash','Source / note'],True)
    for sym,d in assets.items():
        for date,row in d.iterrows():
            p=row['Research Close']; issues=[]
            if pd.notna(p):
                if abs(round(row['Close Difference'],5))>0.01: issues.append('Price difference > $0.01')
                if row['Research Price Source']=='Yahoo': issues.append('Yahoo fallback')
                if row['Yahoo Volume']==0: issues.append('Zero volume')
                if pd.notna(row['Yahoo Stock Splits']) and row['Yahoo Stock Splits']!=0: issues.append('Split')
                if pd.notna(row['Data Quality Status']) and row['Data Quality Status'] != 'Pass': issues.append(str(row['Data Quality Status']))
                if 'yahoo' in str(row['Research Distribution Source']).lower() and row['Research Cash Distribution']!=0: issues.append('Provisional cash source')
            elif pd.notna(row['IBKR Close']) or pd.notna(row['Yahoo Close']): issues.append('Research price excluded / missing')
            if issues: append(s,[sym,date,'; '.join(issues),row['IBKR Close'],row['Yahoo Close'],p,row['Research Cash Distribution'],str(row['Research Distribution Source'])+'; '+str(row['Research Notes'])],formats={1:'mm/dd/yyyy'})
    append(s,['V3 distribution audit'],True)
    for row in audit: append(s,row)
    s=sheet(w,'Liquidity',[14]+[20]*10); append(s,['ETF','Eligible prices','Volume observations','Mean shares','Median shares','Mean dollar volume','Median dollar volume','Zero volume','Unchanged close','Borrow','Bid-ask'],True)
    for sym,d in assets.items():
        p=d['Research Close']; v=d['Yahoo Volume'].where(p.notna()); dv=v*p
        append(s,[sym,p.count(),v.count(),v.mean(),v.median(),dv.mean(),dv.median(),(v==0).sum(),(p.diff()==0).sum(),None,None],formats={i:'#,##0' for i in range(1,9)})
    for a,b in pairs:
        name=f'{a}_{b}'; s=sheet(w,name,[16,16,16,16,16,16,16,18,34,16,16,16,16,16,16,18,34,18,65,16,16,16,16], 'B14')
        append(s,[name,'Sym1',a,'Sym2',b],True); append(s,['Economic relationship','Aggregate US bond exposure; benchmark variants may differ. IUSB includes broader USD bonds; BND float-adjusted.' if sector=='Aggregate' else f'Same sector: {sector}; benchmark and holdings may differ.'])
        append(s,['Period','Start','End','Common prices','Common returns','Correlation','EG statistic','EG p-value','Status'],True)
        for row in results[name]: append(s,row,formats={5:'0.0000',6:'0.0000',7:'0.000000'})
        append(s,[])
        labels=['IBKR','Yahoo','Close','Cash','Log return','Volume','Price source','Cash source']
        append(s,['Date']+[f'{a} {x}' for x in labels]+[f'{b} {x}' for x in labels]+['Package log return','Quality note',f'{a} Close diff',f'{b} Close diff',f'{a} Yahoo cash',f'{b} Yahoo cash'],True)
        # Gray outside eligible history; red for gaps inside eligible history.
        last=len(dates)+13
        for sym,firstcol,closecol,endcol in [(a,'B','D','I'),(b,'J','L','Q')]:
            first=assets[sym]['Research Close'].first_valid_index().to_pydatetime()
            from openpyxl.utils.datetime import to_excel
            cutoff=to_excel(first)
            rng=f'{firstcol}14:{endcol}{last}'
            s.conditional_formatting.add(rng,FormulaRule(formula=[f'$A14<{cutoff}'],fill=PatternFill('solid',fgColor='E7E6E6'),stopIfTrue=True))
            s.conditional_formatting.add(rng,FormulaRule(formula=[f'AND($A14>={cutoff},NOT(ISNUMBER(${closecol}14)))'],fill=PatternFill('solid',fgColor='FFC7CE'),stopIfTrue=True))
        for diff,close,src,block in [('T','D','H','B:I'),('U','L','P','J:Q')]:
            lo,hi=block.split(':'); rng=f'{lo}14:{hi}{last}'
            s.conditional_formatting.add(rng,FormulaRule(formula=[f'AND(ISNUMBER(${close}14),ISNUMBER(${diff}14),ABS(ROUND(${diff}14,5))>0.01)'],fill=PatternFill('solid',fgColor='FCE4D6'),stopIfTrue=True))
            s.conditional_formatting.add(rng,FormulaRule(formula=[f'AND(ISNUMBER(${close}14),OR(${src}14="Yahoo",AND(ISNUMBER(${diff}14),ABS(ROUND(${diff}14,5))>0.0001)))'],fill=PatternFill('solid',fgColor='FFF2CC')))
        cols=FIELDS[:4]+['Return']+FIELDS[4:7]
        da,db=assets[a],assets[b]
        for date,ra,rb in zip(dates,da[cols+FIELDS[7:]].itertuples(index=False,name=None),db[cols+FIELDS[7:]].itertuples(index=False,name=None)):
            note='; '.join(f'{sym}: {r[11]}; {r[10]}' for sym,r in [(a,ra),(b,rb)] if pd.notna(r[2]) and ((pd.notna(r[11]) and r[11]!='Pass') or pd.notna(r[10])))
            append(s,[date,*ra[:8],*rb[:8],ra[4]-rb[4],note,ra[8],rb[8],ra[9],rb[9]],formats={0:'mm/dd/yyyy',**{i:'0.000000' for i in [4,5,12,13,17,21,22]},**{i:'0.0000' for i in [1,2,3,9,10,11,19,20]},6:'#,##0',14:'#,##0'})
    w.save(temp)
    check=load_workbook(temp,read_only=True,data_only=True)
    try:
        if len(check.sheetnames)!=6+len(pairs): raise ValueError('Unexpected worksheet count')
        for a,b in pairs:
            if sum(1 for _ in check[f'{a}_{b}'].values)!=len(dates)+13: raise ValueError(f'{a}_{b}: unexpected row count')
    finally: check.close()
    temp.replace(target); print(f'Saved {target.name}',flush=True)

if __name__=='__main__':
    parser=argparse.ArgumentParser(); parser.add_argument('--sector',choices=SECTORS); parser.add_argument('--v3-dir',type=Path,default=V3_ROOT); args=parser.parse_args(); V3_ROOT=args.v3_dir.resolve()
    for sector in ([args.sector] if args.sector else ['Aggregate']+sorted(k for k in SECTORS if k!='Aggregate')):
        print(f'Processing {sector}',flush=True); generate(sector)
