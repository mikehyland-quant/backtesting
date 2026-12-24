"""Build initial sector pairs workbooks from validated CleanData Excel files.
Install: py -m pip install openpyxl numpy pandas statsmodels xlsxwriter
Run: py build_pairs_v4.py "C:\\path\\to\\CleanData" [--output "C:\\path\\to\\V4"]
"""
import argparse
from pathlib import Path
from itertools import combinations
import re
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from statsmodels.tsa.stattools import coint

MIN_OBS = 120
REQUIRED = ['Date','Clean Close','Clean Distribution','Final Validation','Yahoo Volume']

def read_source(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    data = {}
    try:
        for ws in wb:
            rows = iter(ws.values)
            headers = list(next(rows, ()))
            if not set(REQUIRED).issubset(headers):
                continue
            idx = [headers.index(h) for h in REQUIRED]
            records = []
            for row in rows:
                date, close, cash, valid, volume = [row[i] if i < len(row) else None for i in idx]
                if date is None:
                    continue
                if close is not None:
                    if valid is not True or cash is None or not isinstance(close,(int,float)) or close <= 0 or not isinstance(cash,(int,float)) or close + cash <= 0:
                        raise ValueError(f'{path.name}/{ws.title}/{date}: invalid clean data; review source')
                elif valid is True or cash is not None:
                    raise ValueError(f'{path.name}/{ws.title}/{date}: inconsistent eligibility')
                records.append((pd.Timestamp(date).normalize(),close,cash,volume if valid is True else None))
            df = pd.DataFrame(records, columns=['Date','Close','Cash','Volume']).set_index('Date')
            if df.empty or not df.index.is_unique or not df.index.is_monotonic_increasing:
                raise ValueError(f'{path.name}/{ws.title}: missing, duplicate or unsorted dates')
            if df.Close.notna().sum() == 0:
                raise ValueError(f'{path.name}/{ws.title}: no eligible closes (check Excel formula caches)')
            data[ws.title] = df.astype(float)
    finally:
        wb.close()
    if len(data) != 4:
        raise ValueError(f'{path.name}: expected four security sheets, found {list(data)}')
    calendar = next(iter(data.values())).index
    if any(not d.index.equals(calendar) for d in data.values()):
        raise ValueError(f'{path.name}: inconsistent date grids')
    return data, calendar

def periods(calendar):
    start,end = calendar[0],calendar[-1]
    y = end.year
    return [(f'{start.year}–{y}',start,end),('Full_History',pd.Timestamp('2018-01-01'),end),
            ('Recent_3Y',pd.Timestamp(y-2,1,1),end),('Recent_2Y',pd.Timestamp(y-1,1,1),end),
            ('Recent_1Y',pd.Timestamp(y,1,1),end),
            ('Historical_2018_2020',pd.Timestamp('2018-01-01'),pd.Timestamp('2020-12-31')),
            ('Historical_2021_2023',pd.Timestamp('2021-01-01'),pd.Timestamp('2023-12-31')),
            ('Historical_2024_2026',pd.Timestamp('2024-01-01'),min(end,pd.Timestamp('2026-12-31')))]

def returns(d):
    return np.log((d.Close + d.Cash) / d.Close.shift(1))

def prepare(path):
    data,cal = read_source(path)
    group = path.name.split('_CleanData')[0]
    order = sorted(data, key=lambda s:(data[s].Close.dropna().tail(20).median(),s))
    summary=[]; tables={}; liquidity={}
    for s,d in data.items():
        p=d.Close; v=d.Volume.where(p.notna()); dv=p*v
        liquidity[s] = [p.count(),v.count(),v.mean(),v.median(),dv.mean(),dv.median(),(v==0).sum(),(p.diff()==0).sum(),'Not supplied','Not supplied']
    for a,b in combinations(order,2):
        pair=f'{a}_{b}'; da,db=data[a],data[b]
        ra,rb=returns(da),returns(db)
        t=pd.DataFrame({f'{a} Clean Close':da.Close,f'{a} Clean Distrib':da.Cash,f'{a} Log Return':ra,
                        f'{b} Clean Close':db.Close,f'{b} Clean Distrib':db.Cash,f'{b} Log Return':rb,
                        'Package Log Return':ra-rb})
        tables[pair]=t
        for label,start,end in periods(cal):
            q=t.loc[start:end]; prices=q.iloc[:,[0,3]].dropna(); r=q.iloc[1:,[2,5]].dropna()
            corr=r.corr().iloc[0,1] if len(r)>=MIN_OBS else np.nan
            stat=pval=np.nan; status='OK'
            if len(prices)<MIN_OBS or len(r)<MIN_OBS:
                status='Insufficient observations'
            elif len(prices)!=len(q.loc[prices.index[0]:prices.index[-1]]):
                status='Internal price gap; EG not run'
            else:
                try:
                    stat,pval,_=coint(np.log(prices.iloc[:,0]),np.log(prices.iloc[:,1]),trend='c',autolag='aic')
                    if not np.isfinite(stat): status='Non-finite EG statistic; inspect near-collinearity'
                except (ValueError,np.linalg.LinAlgError) as e:
                    status=f'EG failed: {e}'
            summary.append([pair,a,b,f'Same sector: {group.removeprefix("Sector_").replace("_"," ")}; benchmark and holdings may differ.',label,start,end,len(prices),len(r),corr,stat,pval,status])
    sm=pd.DataFrame(summary,columns=['Pair','Sym1','Sym2','Economic relationship','Period','Start','End','Common prices','Common returns','Correlation','EG statistic','EG p-value','Status'])
    liq=pd.DataFrame(liquidity,index=['Eligible prices','Volume observations','Mean shares','Median shares','Mean dollar volume','Median dollar volume','Zero volume','Unchanged close','Borrow','Bid-ask']); liq.index.name='Metric'
    return group,cal,sm,liq,tables

def write_workbook(path, out, prepared):
    group,cal,sm,liq,tables=prepared
    target=out/f'{group}_V4.xlsx'
    if target.exists(): raise FileExistsError(f'Will not overwrite {target}')
    readme=pd.DataFrame([
      ('Source',path.name),('Scope',f'{len(tables)} pairs; {len(cal)} dates'),
      ('Orientation','Ascending median of last 20 eligible closes; fixed per build.'),
      ('Returns','ln((close + current cash distribution)/previous close); no fill or reinvestment in prices.'),
      ('Package','Sym1 log return minus Sym2 log return.'),
      ('Statistics','Minimum 120 observations; Pearson return correlation; Engle-Granger log clean prices, intercept, AIC; I(1) not independently tested.'),
      ('Periods','Full_History starts 2018; recent periods use calendar years; Recent_3Y and Historical_2024_2026 duplicate for 2026 inputs. Averages retain all eight periods as in old V4.'),
      ('Seasoning','Inherited from CleanData blanks and Final Validation; not applied twice.'),
      ('Missing data','No fill; first return in each statistical period excluded; internal price gaps prevent EG.'),
      ('Liquidity','Yahoo reported volume times clean close; summary only; no liquidity filter.'),
      ('Values','Static Python summary statistics; daily returns are Excel formulas with cached values. Rebuild after source changes.'),
      ('Split treatment','Clean Close is accepted as supplied; no further split adjustment.')],columns=['Topic','Convention / source'])
    with pd.ExcelWriter(target,engine='xlsxwriter',datetime_format='yyyy-mm-dd',date_format='yyyy-mm-dd') as writer:
        book=writer.book
        fmt=book.add_format({'num_format':'0.000000'}); money=book.add_format({'num_format':'0.0000'}); integer=book.add_format({'num_format':'#,##0'}); pformat=book.add_format({'num_format':'0.000E+00'}); head=book.add_format({'bold':True,'bg_color':'#DCE6F1','text_wrap':True,'valign':'vcenter','bottom':1})
        def sheet(df,name,index=False,widths=None,filter_on=True):
            df.to_excel(writer,sheet_name=name,index=index)
            ws=writer.sheets[name]
            headers=([df.index.name or 'Pair'] if index else [])+list(df.columns)
            for j,h in enumerate(headers): ws.write(0,j,h,head)
            ws.set_row(0,30); ws.set_column(0,len(headers)-1,19)
            if widths:
                for first,last,width,style in widths: ws.set_column(first,last,width,style)
            if filter_on: ws.autofilter(0,0,len(df),len(headers)-1)
            return ws
        sheet(readme,'README',widths=[(0,0,25,None),(1,1,110,None)],filter_on=False)
        sheet(sm.replace([np.inf,-np.inf],np.nan),'Pair Summary',widths=[(0,2,15,None),(3,3,68,None),(4,4,28,None),(5,6,13,None),(7,8,16,integer),(9,10,16,fmt),(11,11,16,pformat),(12,12,50,None)])
        labels=[p[0] for p in periods(cal)]
        for field,name,high_good in [('Correlation','Correlation',True),('EG p-value','Cointegration',False)]:
            pivot=sm.pivot(index='Pair',columns='Period',values=field).reindex(index=list(tables),columns=labels)
            result=pivot.copy(); result['Average']=pivot.mean(axis=1); result['Best']=pivot.max(axis=1) if high_good else pivot.min(axis=1); result['Worst']=pivot.min(axis=1) if high_good else pivot.max(axis=1)
            result.loc['Average',labels]=pivot.mean(); result.loc['Best',labels]=pivot.max() if high_good else pivot.min(); result.loc['Worst',labels]=pivot.min() if high_good else pivot.max(); result.index.name='Pair'
            sheet(result,name,index=True,widths=[(0,0,17,None),(1,len(result.columns),24,fmt if high_good else pformat)],filter_on=False)
        sheet(liq,'Liquidity',index=True,widths=[(0,0,27,None),(1,len(liq.columns),20,integer)],filter_on=False)
        for name,t in tables.items():
            ws=sheet(t.reset_index(),name,widths=[(0,0,13,None),(1,2,19,money),(3,3,19,fmt),(4,5,19,money),(6,7,19,fmt)])
            # Return formulas with cached Python results for immediate reading in Excel/Python.
            for i,row in enumerate(t.itertuples(index=False,name=None),start=1):
                if i==1: continue
                r=i+1; prev=r-1
                for j,formula in [(3,f'=IF(COUNT(B{prev},B{r},C{r})=3,LN((B{r}+C{r})/B{prev}),"")'),(6,f'=IF(COUNT(E{prev},E{r},F{r})=3,LN((E{r}+F{r})/E{prev}),"")'),(7,f'=IF(COUNT(D{r},G{r})=2,D{r}-G{r},"")')]:
                    v=row[j-1]; ws.write_formula(i,j,formula,fmt,float(v) if pd.notna(v) else '')
    return target

def main():
    parser=argparse.ArgumentParser(description=__doc__)
    root = Path(__file__).resolve().parent
    parser.add_argument('input',nargs='?',type=Path,default=root/'Clean Data',help='Input folder (default: Clean Data beside this script).')
    parser.add_argument('--output',type=Path,help='Output folder (default: Initial Pairs Analysis beside this script).')
    parser.add_argument('--check-only',action='store_true',help='Validate sources and calculate statistics without writing workbooks.')
    args=parser.parse_args(); out=args.output or root/'Initial Pairs Analysis'
    if not args.input.is_dir(): parser.error(f'Input folder does not exist: {args.input}')
    print(f'Input: {args.input.resolve()}\nOutput: {out.resolve()}',flush=True)
    paths=sorted(p for p in args.input.glob('Sector_*_CleanData*.xlsx') if re.fullmatch(r'Sector_.+_CleanData(?:\s*\(\d+\))?\.xlsx',p.name))
    if not paths: parser.error('No sector CleanData workbooks found')
    groups=[p.name.split('_CleanData')[0] for p in paths]
    if len(set(groups))!=len(groups): parser.error('Multiple copies of a sector workbook; keep only the intended version in the input folder.')
    if not args.check_only: out.mkdir(parents=True,exist_ok=True)
    for p in paths:
        prepared=prepare(p)
        print(f'{p.name}: {len(prepared[1])} dates, {len(prepared[4])} pairs',flush=True)
        if not args.check_only: print('  Saved:',write_workbook(p,out,prepared),flush=True)
    print(f'Complete: {len(paths)} sectors, {6*len(paths)} pairs.')

if __name__=='__main__': main()
