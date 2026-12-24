"""Build Industry_InitialPairs.xlsx from the sibling Clean Data folder.
Run from Initial Pairs Analysis. No template required.
Dependencies: numpy, pandas, openpyxl, statsmodels, xlsxwriter.
"""
import argparse
from pathlib import Path
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from statsmodels.tsa.stattools import coint

MIN_OBS = 120
PAIRS = [
    ('BBH','IBB','Biotechnology'),
    ('FTXR','IYT','Transportation'),
    ('IEO','PXE','Oil and gas exploration'),
    ('IEZ','OIH','Oilfield services'),
    ('IHE','PJP','Pharmaceuticals'),
    ('ITA','PPA','Aerospace and defense'),
    ('ITB','PKB','Homebuilding and construction'),
    ('KBE','KRE','Banking'),
    ('SMH','SOXX','Semiconductors'),
]
REQUIRED = ['Date','Clean Close','Clean Distribution','Final Validation']

def read_source(path):
    data = {}
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        for sym in sorted({s for a,b,_ in PAIRS for s in (a,b)}):
            rows = iter(wb[sym].values)
            headers = list(next(rows))
            idx = [headers.index(h) for h in REQUIRED]
            records = []
            for row in rows:
                dt, close, cash, valid = [row[i] if i < len(row) else None for i in idx]
                if dt is None:
                    continue
                close = None if close == '' else close
                cash = None if cash == '' else cash
                if close is not None:
                    if (valid is not True or not isinstance(close,(int,float)) or not isinstance(cash,(int,float)) or not np.isfinite(close) or not np.isfinite(cash) or close <= 0 or close+cash <= 0):
                        raise ValueError(f'{sym}/{dt}: invalid clean data; recalculate and review source in Excel')
                elif valid is True or cash is not None or valid is not False:
                    raise ValueError(f'{sym}/{dt}: inconsistent eligibility or missing formula cache')
                records.append((pd.Timestamp(dt).normalize(),close,cash))
            df = pd.DataFrame(records,columns=['Date','Close','Cash']).set_index('Date').astype(float)
            if df.empty or not df.index.is_unique or not df.index.is_monotonic_increasing or not df.Close.notna().any():
                raise ValueError(f'{sym}: invalid date grid or no eligible closes')
            data[sym] = df
            print(f'{sym}: {df.Close.count()} eligible prices',flush=True)
    finally:
        wb.close()
    cal = next(iter(data.values())).index
    if len(cal)!=2491 or cal[0]!=pd.Timestamp('2017-01-03') or cal[-1]!=pd.Timestamp('2026-11-30') or any(not d.index.equals(cal) for d in data.values()):
        raise ValueError('Unexpected or inconsistent trading-date grids')
    return data,cal

def periods(cal):
    start,end=cal[0],cal[-1]; y=end.year
    return [(f'{start.year}–{y}',start,end),('Full_History',pd.Timestamp('2018-01-01'),end),
            ('Recent_3Y',pd.Timestamp(y-2,1,1),end),('Recent_2Y',pd.Timestamp(y-1,1,1),end),
            ('Recent_1Y',pd.Timestamp(y,1,1),end),
            ('Historical_2018_2020',pd.Timestamp('2018-01-01'),pd.Timestamp('2020-12-31')),
            ('Historical_2021_2023',pd.Timestamp('2021-01-01'),pd.Timestamp('2023-12-31')),
            ('Historical_2024_2026',pd.Timestamp('2024-01-01'),end)]

def returns(d):
    return np.log((d.Close+d.Cash)/d.Close.shift(1))

def prepare(data,cal):
    summary=[]; tables={}
    oriented=[]
    for a,b,relationship in PAIRS:
        a,b=sorted((a,b),key=lambda s:(data[s].Close.dropna().tail(20).median(),s))
        oriented.append((a,b,relationship))
    for a,b,relationship in sorted(oriented):
        pair=f'{a}_{b}'; da,db=data[a],data[b]; ra,rb=returns(da),returns(db)
        t=pd.DataFrame({f'{a} Clean Close':da.Close,f'{a} Clean Distrib':da.Cash,f'{a} Log Return':ra,
                        f'{b} Clean Close':db.Close,f'{b} Clean Distrib':db.Cash,f'{b} Log Return':rb,
                        'Package Log Return':ra-rb})
        tables[pair]=t
        for label,start,end in periods(cal):
            q=t.loc[start:end]; prices=q.iloc[:,[0,3]].dropna(); r=q.iloc[1:,[2,5]].dropna()
            corr=r.corr().iloc[0,1] if len(r)>=MIN_OBS else np.nan
            stat=pval=np.nan; status='OK'
            if len(prices)<MIN_OBS or len(r)<MIN_OBS: status='Insufficient observations'
            elif len(prices)!=len(q.loc[prices.index[0]:prices.index[-1]]): status='Internal price gap; EG not run'
            else:
                try:
                    stat,pval,_=coint(np.log(prices.iloc[:,0]),np.log(prices.iloc[:,1]),trend='c',autolag='aic')
                    if not np.isfinite(stat): status='Non-finite EG statistic; inspect near-collinearity'
                except (ValueError,np.linalg.LinAlgError) as e: status=f'EG failed: {e}'
            summary.append([pair,a,b,relationship,label,start,end,len(prices),len(r),corr,stat,pval,status])
        print(f'{pair}: statistics completed',flush=True)
    sm=pd.DataFrame(summary,columns=['Pair','Sym1','Sym2','Economic relationship','Period','Start','End','Common prices','Common returns','Correlation','EG statistic','EG p-value','Status'])
    return sm,tables

def write_workbook(path,target,cal,sm,tables):
    readme=pd.DataFrame([
      ('Source',path.name),('Scope',f'{len(tables)} pairs; {len(cal)} dates; LEN and MOG excluded (Corp_NonLiberty).'),
      ('Orientation','Ascending median of last 20 eligible closes; fixed per build. Pair tabs sorted alphabetically.'),
      ('Returns','ln((close + current cash distribution)/previous close); no fill or reinvestment in prices.'),
      ('Package','Sym1 log return minus Sym2 log return.'),
      ('Statistics','Minimum 120 observations; Pearson return correlation; Engle-Granger log clean prices, intercept, AIC; I(1) not independently tested.'),
      ('Periods','Full_History starts 2018; recent periods use calendar years; Recent_3Y and Historical_2024_2026 duplicate. Averages retain all eight periods.'),
      ('Seasoning','Inherited from CleanData blanks and Final Validation; not applied twice.'),
      ('Missing data','No fill; first return in each statistical period excluded; internal price gaps prevent EG.'),
      ('Liquidity','Deferred to trade economics; no liquidity tab.'),
      ('Values','Static Python summary statistics; daily returns are Excel formulas with cached values. Rebuild after source changes.'),
      ('Split treatment','Clean Close accepted as supplied; no further split adjustment.')],columns=['Topic','Convention / source'])
    with pd.ExcelWriter(target,engine='xlsxwriter',datetime_format='yyyy-mm-dd',date_format='yyyy-mm-dd') as writer:
        book=writer.book
        fmt=book.add_format({'num_format':'0.000000'}); pct=book.add_format({'num_format':'0.00%'}); integer=book.add_format({'num_format':'#,##0'}); pformat=book.add_format({'num_format':'0.000E+00'}); head=book.add_format({'bold':True,'bg_color':'#DCE6F1','text_wrap':True,'align':'center','valign':'vcenter','bottom':1})
        def sheet(df,name,index=False,widths=None,filter_on=True):
            df.to_excel(writer,sheet_name=name,index=index)
            ws=writer.sheets[name]
            headers=([df.index.name or 'Pair'] if index else [])+list(df.columns)
            for j,h in enumerate(headers): ws.write(0,j,h,head)
            ws.set_row(0,30); ws.set_column(0,len(headers)-1,19)
            for first,last,width,style in widths or []: ws.set_column(first,last,width,style)
            if filter_on: ws.autofilter(0,0,len(df),len(headers)-1)
            return ws
        sheet(readme,'README',widths=[(0,0,25,None),(1,1,110,None)],filter_on=False)
        sheet(sm.replace([np.inf,-np.inf],np.nan),'Pair Summary',widths=[(0,2,15,None),(3,3,42,None),(4,4,28,None),(5,6,13,None),(7,8,16,integer),(9,10,16,fmt),(11,11,16,pformat),(12,12,50,None)])
        labels=[p[0] for p in periods(cal)]
        for field,name,high_good in [('Correlation','Correlation',True),('EG p-value','Cointegration',False)]:
            pivot=sm.pivot(index='Pair',columns='Period',values=field).reindex(index=list(tables),columns=labels)
            result=pivot.copy(); result['Average']=pivot.mean(axis=1); result['Best']=pivot.max(axis=1) if high_good else pivot.min(axis=1); result['Worst']=pivot.min(axis=1) if high_good else pivot.max(axis=1)
            result.loc['Average',labels]=pivot.mean(); result.loc['Best',labels]=pivot.max() if high_good else pivot.min(); result.loc['Worst',labels]=pivot.min() if high_good else pivot.max(); result.index.name='Pair'
            ws=sheet(result,name,index=True,widths=[(0,0,18,None),(1,len(result.columns),18,pct)],filter_on=False); ws.set_row(0,45)
        for name,t in tables.items():
            ws=sheet(t.reset_index(),name,widths=[(0,0,13,None),(1,2,19,fmt),(3,3,19,pct),(4,5,19,fmt),(6,7,19,pct)])
            for i,row in enumerate(t.itertuples(index=False,name=None),start=1):
                if i==1: continue
                r=i+1; prev=r-1
                for j,formula in [(3,f'=IF(COUNT(B{prev},B{r},C{r})=3,LN((B{r}+C{r})/B{prev}),"")'),(6,f'=IF(COUNT(E{prev},E{r},F{r})=3,LN((E{r}+F{r})/E{prev}),"")'),(7,f'=IF(COUNT(D{r},G{r})=2,D{r}-G{r},"")')]:
                    v=row[j-1]; ws.write_formula(i,j,formula,pct,float(v) if pd.notna(v) else '')

def main():
    root=Path(__file__).resolve().parent
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--input',type=Path,default=root.parent/'Clean Data'/'Industry_CleanData.xlsx')
    p.add_argument('--output',type=Path,default=root/'Industry_InitialPairs.xlsx')
    p.add_argument('--check-only',action='store_true')
    args=p.parse_args()
    if not args.input.is_file(): p.error(f'Missing input: {args.input}')
    if not args.check_only and args.output.exists(): p.error(f'Will not overwrite {args.output}')
    data,cal=read_source(args.input)
    if args.check_only:
        print(f'Validated {len(data)} symbols, {len(cal)} dates, {len(PAIRS)} pairs.'); return
    sm,tables=prepare(data,cal)
    args.output.parent.mkdir(parents=True,exist_ok=True)
    temporary=args.output.with_name(args.output.stem+'.building.xlsx')
    if temporary.exists(): raise FileExistsError(temporary)
    try:
        write_workbook(args.input,temporary,cal,sm,tables)
        if args.output.exists(): raise FileExistsError(args.output)
        temporary.rename(args.output)
    finally:
        if temporary.exists(): temporary.unlink()
    print(f'Created {args.output}: {len(tables)} pairs, {len(cal)} dates.')

if __name__=='__main__': main()
