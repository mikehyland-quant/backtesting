"""Build four InitialPairs workbooks from Clean Data; save to sibling Initial Pairs Analysis."""
import argparse
from pathlib import Path
from itertools import combinations
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from statsmodels.tsa.stattools import coint

MIN_OBS = 120
GROUPS = {
    'FI_Agg': [('AGG','BBAG','BND','IUSB','SCHZ','SPAB')],
    'Region_EuropeEurozone': [('BBEU','IEUR','IEV','VGK'), ('EZU','FEZ')],
    'Region_EmMktsEq': [('AVEM','BBEM','EEM','FNDE','IEMG'), ('SCHE','SPEM','VWO')],
    'Region_Countries': [('BBCA','EWC'), ('BBJP','EWJ','FLJP'), ('EWA','FLAU'),
        ('EWG','FGM'), ('EWT','FLTW'), ('EWU','FLGB'), ('EWW','FLMX'),
        ('EWY','FLKR'), ('EWZ','FLBR'), ('FLCH','MCHI'), ('FLIN','INDA')],
}

def pairs_for(group):
    return [p for bucket in GROUPS[group] for p in combinations(bucket, 2)]

REQUIRED = ['Date','Clean Close','Clean Distribution','Final Validation']

def read_source(path, group):
    wb = load_workbook(path, read_only=True, data_only=True)
    data = {}
    try:
        for ws in wb:
            if group == 'FI_Agg' and ws.title == 'BKAG':
                continue
            rows = iter(ws.values)
            headers = list(next(rows, ()))
            if not set(REQUIRED).issubset(headers):
                continue
            idx = [headers.index(h) for h in REQUIRED]
            records = []
            for row in rows:
                date, close, cash, valid = [row[i] if i < len(row) else None for i in idx]
                if date is None:
                    continue
                if close is not None:
                    if valid is not True or cash is None or not isinstance(close,(int,float)) or close <= 0 or not isinstance(cash,(int,float)) or close + cash <= 0:
                        raise ValueError(f'{path.name}/{ws.title}/{date}: invalid clean data; review source')
                elif valid is True or cash is not None:
                    raise ValueError(f'{path.name}/{ws.title}/{date}: inconsistent eligibility')
                records.append((pd.Timestamp(date).normalize(),close,cash))
            df = pd.DataFrame(records, columns=['Date','Close','Cash']).set_index('Date')
            if df.empty or not df.index.is_unique or not df.index.is_monotonic_increasing:
                raise ValueError(f'{path.name}/{ws.title}: missing, duplicate or unsorted dates')
            if df.Close.notna().sum() == 0:
                raise ValueError(f'{path.name}/{ws.title}: no eligible closes (check Excel formula caches)')
            data[ws.title] = df.astype(float)
    finally:
        wb.close()
    expected = {s for bucket in GROUPS[group] for s in bucket}
    allowed_unused = {'BKAG'} if group == 'FI_Agg' else set()
    if not expected.issubset(data) or set(data) - expected - allowed_unused:
        raise ValueError(f'{path.name}: unexpected security sheets; expected configured tickers, found {list(data)}')
    data = {ticker: df for ticker, df in data.items() if ticker in expected}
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
    group = path.name.split('_CleanData')[0]
    data,cal = read_source(path, group)
    summary=[]; tables={}
    for pair_symbols in pairs_for(group):
        a,b = sorted(pair_symbols, key=lambda s:(data[s].Close.dropna().tail(20).median(),s))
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
            summary.append([pair,a,b,{'FI_Agg':'US aggregate bond ETFs', 'Region_EuropeEurozone':'Same developed Europe or eurozone group; mandates may differ', 'Region_EmMktsEq':'Same emerging market South Korea classification; mandates may differ', 'Region_Countries':'Same country equity ETFs; mandates may differ'}[group],label,start,end,len(prices),len(r),corr,stat,pval,status])
    sm=pd.DataFrame(summary,columns=['Pair','Sym1','Sym2','Economic relationship','Period','Start','End','Common prices','Common returns','Correlation','EG statistic','EG p-value','Status'])
    return group,cal,sm,tables

def write_workbook(path, out, prepared):
    group,cal,sm,tables=prepared
    target=out/f'{group}_InitialPairs.xlsx'
    if target.exists(): raise FileExistsError(f'Will not overwrite {target}')
    readme=pd.DataFrame([
      ('Source',path.name),('Pair selection','Matched to PAIR INPUTS in 2026 Pairs Trading(1).xlsm; no cross-subgroup combinations.'),('Scope',f'{len(tables)} pairs; {len(cal)} dates'),
      ('Orientation','Ascending median of last 20 eligible closes; fixed per build.'),
      ('Returns','ln((close + current cash distribution)/previous close); no fill or reinvestment in prices.'),
      ('Package','Sym1 log return minus Sym2 log return.'),
      ('Statistics','Minimum 120 observations; Pearson return correlation; Engle-Granger log clean prices, intercept, AIC; I(1) not independently tested.'),
      ('Periods','Full_History starts 2018; recent periods use calendar years; Recent_3Y and Historical_2024_2026 duplicate for 2026 inputs. Averages retain all eight periods as in old V4.'),
      ('Seasoning','Inherited from CleanData blanks and Final Validation; not applied twice.'),
      ('Missing data','No fill; first return in each statistical period excluded; internal price gaps prevent EG.'),
      ('Liquidity','Deferred to trade economics; no liquidity tab.'),
      ('Values','Static Python summary statistics; daily returns are Excel formulas with cached values. Rebuild after source changes.'),
      ('Split treatment','Clean Close is accepted as supplied; no further split adjustment.')],columns=['Topic','Convention / source'])
    with pd.ExcelWriter(target,engine='xlsxwriter',datetime_format='yyyy-mm-dd',date_format='yyyy-mm-dd') as writer:
        book=writer.book
        fmt=book.add_format({'num_format':'0.000000'}); money=book.add_format({'num_format':'0.000000'}); pct=book.add_format({'num_format':'0.00%'}); integer=book.add_format({'num_format':'#,##0'}); pformat=book.add_format({'num_format':'0.000E+00'}); head=book.add_format({'bold':True,'bg_color':'#DCE6F1','text_wrap':True,'align':'center','valign':'vcenter','bottom':1})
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
            ws=sheet(result,name,index=True,widths=[(0,0,18,None),(1,len(result.columns),18,pct)],filter_on=False)
            ws.set_row(0,45)
        for name,t in tables.items():
            ws=sheet(t.reset_index(),name,widths=[(0,0,13,None),(1,2,19,money),(3,3,19,pct),(4,5,19,money),(6,7,19,pct)])
            # Return formulas with cached Python results for immediate reading in Excel/Python.
            for i,row in enumerate(t.itertuples(index=False,name=None),start=1):
                if i==1: continue
                r=i+1; prev=r-1
                for j,formula in [(3,f'=IF(COUNT(B{prev},B{r},C{r})=3,LN((B{r}+C{r})/B{prev}),"")'),(6,f'=IF(COUNT(E{prev},E{r},F{r})=3,LN((E{r}+F{r})/E{prev}),"")'),(7,f'=IF(COUNT(D{r},G{r})=2,D{r}-G{r},"")')]:
                    v=row[j-1]; ws.write_formula(i,j,formula,pct,float(v) if pd.notna(v) else '')
    return target

def main():
    parser=argparse.ArgumentParser(description=__doc__)
    root=Path(__file__).resolve().parent
    parser.add_argument('input',nargs='?',type=Path,default=root)
    parser.add_argument('--output',type=Path,default=root.parent/'Initial Pairs Analysis')
    parser.add_argument('--check-only',action='store_true')
    args=parser.parse_args(); out=args.output
    print(f'Input: {args.input.resolve()}\nOutput: {out.resolve()}',flush=True)
    paths=[args.input/f'{group}_CleanData.xlsx' for group in GROUPS]
    for p in paths:
        if not p.is_file(): parser.error(f'Missing input: {p}')
        target=out/p.name.replace('_CleanData.xlsx','_InitialPairs.xlsx')
        if not args.check_only and target.exists(): parser.error(f'Will not overwrite {target}')
    if not args.check_only: out.mkdir(parents=True,exist_ok=True)
    total=0
    for p in paths:
        prepared=prepare(p)
        n=len(prepared[3]); total+=n
        print(f'{p.name}: {len(prepared[1])} dates, {n} pairs',flush=True)
        if not args.check_only: print('  Saved:',write_workbook(p,out,prepared),flush=True)
    print(f'Complete: {len(paths)} workbooks, {total} pairs.')

if __name__=='__main__': main()
