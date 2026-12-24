"""Generate Chapter 7 regression workbooks. Requires numpy and xlsxwriter.
Default: Utilities pilot. --all: every matched InitialPairs/DMAStats group.
Run from any directory; defaults are relative to this script.
"""
import argparse, io, re, zipfile, xml.etree.ElementTree as ET
from pathlib import Path
from contextlib import ExitStack
import numpy as np
import xlsxwriter
DMA=(3,5,10,15,20,30,40,60,90,180,270)
H=(1,2,3,4,5,7,9,10,11,13,15,20,25,30,40,50,60)
TARGET_FREQ=(5,10,15,20,25,30,40,50)
FULL='2017–2026'
NS={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
RID='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'

def read_source(data):
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        ss=[''.join(t.text or '' for t in s.findall('.//m:t',NS)) for s in ET.fromstring(z.read('xl/sharedStrings.xml'))] if 'xl/sharedStrings.xml' in z.namelist() else []
        rel={r.get('Id'):r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}; sheets={}
        for sh in ET.fromstring(z.read('xl/workbook.xml')).findall('m:sheets/m:sheet',NS):
            name=sh.get('name')
            if name!='Pair Summary' and '_' not in name: continue
            target=rel[sh.get(RID)]; path=target.lstrip('/') if target.startswith('/') else 'xl/'+target
            rows=[]
            for row in ET.fromstring(z.read(path)).findall('.//m:row',NS):
                vals={}
                for c in row:
                    col=re.match('[A-Z]+',c.get('r')).group(); v=c.find('m:v',NS); typ=c.get('t')
                    if typ=='inlineStr': val=''.join(t.text or '' for t in c.findall('.//m:t',NS))
                    elif v is None or v.text is None or typ=='e': val=None
                    elif typ=='s': val=ss[int(v.text)]
                    elif typ in ('str','b'): val=v.text
                    else: val=float(v.text)
                    vals[col]=val
                rows.append(vals)
            sheets[name]=rows
        return sheets

def colmap(rows): return {v:k for k,v in rows[0].items() if v is not None}
def array(rows,col): return np.array([r.get(col) for r in rows],float)
def dates_rows(rows): return [r for r in rows[1:] if isinstance(r.get('A'),(int,float))]

def forwards(r):
    """Each target uses exactly the next h source trading rows; no bridging missing returns."""
    n=len(r); y=np.full((n,len(H)),np.nan)
    sums=np.r_[0.,np.cumsum(np.where(np.isfinite(r),r,0))]; bad=np.r_[0,np.cumsum(~np.isfinite(r))]
    for j,h in enumerate(H):
        if n<=h: continue
        t=np.arange(n-h); v=sums[t+h+1]-sums[t+1]; v[bad[t+h+1]!=bad[t+1]]=np.nan; y[t,j]=v
    return y

def frequencies(x):
    """Historical fraction strictly outside zero-centered k times sample SD."""
    if len(x)<2: return [None]*3
    sd=np.std(x,ddof=1)
    if not np.isfinite(sd) or sd<=0: return [None]*3
    return [float(np.mean(np.abs(x)>k*sd)) for k in (1,2,3)]

def regress(x,y,idx,dates,h):
    n=len(idx); result=[n,dates[idx[0]] if n else None,dates[idx[-1]] if n else None]
    freq=frequencies(x[idx])
    if n<3: return result+[None]*11+freq
    a=x[idx]; b=y[idx]; am=a.mean(); bm=b.mean(); u=a-am; v=b-bm; xx=u@u; yy=v@v
    if xx<=0 or yy<=0: return result+[None,None,None,None,am,np.std(a,ddof=1),None,None,None,None,None]+freq
    beta=(u@v)/xx; alpha=bm-beta*am; e=v-beta*u; r2=max(0.,min(1.,1-(e@e)/yy)); sd=np.std(a,ddof=1)
    # Bartlett HAC for slope with intercept; zero scores for excluded trading dates preserve lag distance.
    lag=min(len(x)-1,max(h-1,int(4*(n/100)**(2/9))))
    q=np.zeros(len(x)); q[idx]=u*e; meat=q@q
    for k in range(1,lag+1): meat+=2*(1-k/(lag+1))*(q[k:]@q[:-k])
    se=np.sqrt(max(0.,meat)*n/(n-2))/xx; t=beta/se if se>0 else None
    return result+[beta,alpha,r2,-np.sign(beta)*r2,am,sd,np.sqrt((e@e)/(n-2)),t,lag,-beta*sd,-2*beta*sd]+freq

HEAD=['Group','Pair','Period','Sample','DMA','Forward days','Count','First signal','Last signal','Beta','Intercept bp','R²','Signed R²','Signal mean bp','Signal SD bp','Residual SD bp','HAC t','HAC lags','Expected 1 SD convergence bp','Expected 2 SD convergence bp','Frequency 1SD','Frequency 2SD','Frequency 3SD']

def calculate(group,initial,dma):
    a=read_source(initial); b=read_source(dma); periods={}
    for row in a['Pair Summary'][1:]:
        if isinstance(row.get('F'),(int,float)) and isinstance(row.get('G'),(int,float)):
            periods.setdefault(row['A'],[]).append((row['E'],row['F'],row['G']))
    if not periods: raise ValueError(f'{group}: no Pair Summary periods found')
    for pair,pp in periods.items():
        five=[(start,end) for name,start,end in pp if name=='Recent_5Y']
        if five != [(44562,46356)]:
            raise ValueError(f'{group}: {pair} missing or incorrect Recent_5Y (2022-01-01 through 2026-11-30); update InitialPairs first')
    results=[]; entry=[]
    for pair,pp in periods.items():
        ar=dates_rows(a[pair]); br=dates_rows(b[pair]); ac=colmap(a[pair]); bc=colmap(b[pair]); dates=array(ar,'A'); dd=array(br,'A')
        if not np.array_equal(dates,dd) or np.any(np.diff(dates)<=0): raise ValueError(f'{pair}: date grids differ or are unsorted')
        sa,sb=pair.split('_',1)
        for label in (sa+' Clean Close',sa+' Clean Distrib',sb+' Clean Close',sb+' Clean Distrib'):
            if not np.allclose(array(ar,ac[label]),array(br,bc[label]),rtol=0,atol=1e-10,equal_nan=True): raise ValueError(f'{pair}: source mismatch {label}')
        r=array(ar,ac['Package Log Return'])*10000
        x=np.column_stack([array(br,bc[f'Package bp {n}']) for n in DMA]); common=np.isfinite(x).all(axis=1)
        flag=np.array([str(row.get(bc['Common Sample'])).lower() in ('1','1.0','true') for row in br]);
        if not np.array_equal(flag,common): raise ValueError(f'{pair}: Common Sample mismatch')
        y=forwards(r); future=np.full(len(dates),np.inf); future[:-H[-1]]=dates[H[-1]:]
        # Validate selected forward sums against direct calculation.
        for j,h in enumerate(H):
            for t in np.flatnonzero(np.isfinite(y[:,j]))[::137]:
                assert np.isclose(y[t,j],sum(r[t+1:t+h+1]),atol=1e-8)
        for period,start,end in pp:
            base=(dates>=start)&(future<=end)&np.isfinite(y).all(axis=1)
            for sample in ('Common','Maximum'):
                for i,n in enumerate(DMA):
                    idx=np.flatnonzero(base & (common if sample=='Common' else np.isfinite(x[:,i])))
                    fits={h:regress(x[:,i],y[:,j],idx,dates,h) for j,h in enumerate(H)}
                    for h in H: results.append([group,pair,period,sample,n,h]+fits[h])
                    entry.extend(entry_rows([group,pair,period,sample,n],x[idx,i],fits))
        print(group,pair,'full common signals',int((common&np.isfinite(y).all(axis=1)).sum()),flush=True)
    return results,entry

ENTRY_HEAD=['Group','Pair','Period','Sample','DMA','Count','Target frequency','Threshold bp','Actual frequency','Qualifying count','Mean absolute signal bp','5d beta','10d beta','5d threshold convergence bp','10d threshold convergence bp','5d mean signal convergence bp','10d mean signal convergence bp']

def entry_rows(key,x,fits):
    # Use the actual matched regression dates, not the longer DMA-only sample.
    a=np.abs(x); n=len(a); b5=fits[5][3]; b10=fits[10][3]
    def conv(beta,level):
        return -beta*level if beta is not None and level is not None else None
    out=[]
    for f in TARGET_FREQ:
        threshold=float(np.percentile(a,100-f)) if n else None
        hits=a[a>threshold] if n else a
        count=len(hits); mean=float(hits.mean()) if count else None
        out.append(key+[n,f/100,threshold,count/n if n else None,count,mean,b5,b10,conv(b5,threshold),conv(b10,threshold),conv(b5,mean),conv(b10,mean)])
    return out

def clean(v):
    if isinstance(v,np.generic): v=v.item()
    return None if isinstance(v,float) and not np.isfinite(v) else v

def table(wb,name,headers,rows,widths=None,formats=None,heat=None):
    sh=wb.add_worksheet(name); hd=wb.add_format({'bold':True,'font_color':'white','bg_color':'#17365D','text_wrap':True,'valign':'vcenter'}); sh.set_row(0,32); sh.write_row(0,0,headers,hd)
    for j in range(len(headers)):
        fmt=wb.add_format({'num_format':formats[j]}) if formats and j in formats else None
        if name=='README': fmt=wb.add_format({'text_wrap':True,'valign':'top'})
        sh.set_column(j,j,(widths or {}).get(j,14),fmt)
    for i,row in enumerate(rows,1):
        if name=='README': sh.set_row(i,max(32,15*(len(str(row[1]))//90+2)))
        sh.write_row(i,0,[clean(v) for v in row])
    if rows: sh.autofilter(0,0,len(rows),len(headers)-1)
    if heat and rows: sh.conditional_format(1,heat[0],len(rows),heat[1],{'type':'3_color_scale','min_color':'#F3C9C5','mid_color':'#FFFFFF','max_color':'#A9D5C0'})
    return sh

README=[
('Data lineage: 1. Clean Data','Original validated Clean Close and Clean Distribution data; indirect input only.'),
('Data lineage: 2. Initial Pairs Analysis','Read individual pair tabs: Package Log Return, decimal log return of A minus B including current distributions. Convert to bp by multiplying by 10,000. Read exact historical period boundaries from Pair Summary.'),
('Data lineage: 3. DMA Stats','Read individual pair tabs: Package bp N, already in bp, full local cash adjustment, lagged scalar; no recalculation. Verify source dates and Common Sample flags exactly; closes and distributions must match within absolute tolerance 1e-10 (zero relative tolerance), including matching missing values.'),
('Data lineage: 4. Predictive Regression','Output only. Source Files lists exact input filenames. No input files modified.'),
('DMA grid',str(DMA)),('Forward grid',str(H)+' trading days; original paper grid plus exact 10-day horizon.'),
('Regression','OLS with intercept: sum of package log returns t+1 through t+h (bp) = alpha + beta * package price at t (bp) + residual. Negative beta indicates mean reversion; it is not literally the fraction of the moving signal that disappears.'),
('Forward alignment','Exclude current return; require every daily return in the next 60 source trading rows to be valid. No filling or skipping missing observations. Require the 60th future date to be within the historical period for every horizon.'),
('Maximum sample','All eligible dates for the individual DMA, matched across all 17 forward horizons. Not the maximum possible dates for each individual horizon.'),
('Common Sample','All 11 DMA signals must be valid, plus the same forward eligibility as Maximum. Identical dates across DMA and horizon combinations within each pair and period. Short histories may have no common sample; consult Maximum.'),
('Recent_5Y','January 1, 2022 through November 30, 2026; validated against InitialPairs Pair Summary for every pair. All nine periods are retained in All Stats and Convergence Capture. The principal matrix tabs retain the full 2017–2026 sample. The same 60-day forward cutoff applies.'),
('Historical periods','Inherit exact Pair Summary boundaries. Signal may use prior history; future returns must end within period. Different pairs can have different eligible dates.'),
('HAC t-statistic','Newey-West Bartlett kernel, lag=max(h-1, floor(4*(n/100)^(2/9))), capped at grid length minus one. Small sample factor n/(n-2). Excluded dates have zero score so lag distances are trading-row distances. Lag choice is provisional; dependence may extend further.'),
('Signed R²','-sign(beta) × R². Positive is mean reversion, negative is momentum. Ordinary R² is nonnegative.'),
('Residual SD','Residual standard error in bp: sqrt(SSE/(n-2)). Signal SD uses sample standard deviation on the actual regression dates.'),
('Expected convergence','-beta × signal SD (or twice SD), incremental fitted mean-reverting return in bp, excluding intercept. Negative values indicate continuation. Not a forecast of net trading P&L.'),
('Best combinations','Rank by signed R² on common full sample; only negative beta candidates. Descriptive in-sample maxima, not selected trading parameters. Boundary flag identifies grid endpoints.'),
('Missing results','Blank means unavailable, fewer than 3 observations, constant regressor/target, or undefined statistic. Counts are overlapping observations, not independent sample sizes.'),
('Frequency 1SD / 2SD / 3SD','Percentage of valid package prices strictly outside +/- k times sample SD (k=1, 2, 3), measured from zero, not the sample mean. Normal zero-centered benchmarks: 31.73%, 4.55%, 0.27%. Blank if fewer than two observations or zero/undefined SD. Full-period SD is descriptive, not a live entry threshold. Consecutive qualifying dates count separately; not trade frequency. Calculated using exactly the regression signal dates for the selected DMA, period and sample; identical across forward horizons because the horizons share dates.'),
('Convergence Capture','For each fixed pair, DMA, period and sample, peak R² is the highest signed R² among negative-beta fits. Peak convergence is the largest positive Conv 2SD across tested horizons. Ties use earliest horizon. Capture at 5d and 10d divides the corresponding Conv 2SD by peak positive convergence; negative values indicate continuation; blank if no positive peak or unavailable. Gross slope-based estimates, not realized profit. All horizons share observation dates.'),
('Fixed income interpretation','Emphasize recent five years and shorter periods; full history may be disproportionately influenced by March 2020 and is retained for context.'),
('Empirical entry thresholds','For each pair, DMA, period and sample, calculate linear empirical percentiles of absolute package prices at 100 minus target frequency (5, 10, 15, 20, 25, 30, 40, 50 percent). Recalculate from DMAStats daily package prices on the exact matched regression dates; do not import longer-sample DMAStats thresholds. Actual frequency counts strict exceedances, so ties and small samples may differ from the target. Empty samples have blank thresholds and frequencies.'),
('Entry convergence','For 5 and 10 days, threshold convergence = -beta times threshold; mean signal convergence = -beta times mean absolute signal among strict exceedances. Both exclude intercept and costs; negative indicates continuation. Mean signal convergence is a fitted estimate, not observed conditional realized return. Frequency is not trade count or capital utilization. Full-period thresholds are descriptive and must be calibrated without future data in backtesting.'),
('Entry sheets','Entry Thresholds presents recent 3Y common sample in wide format, one row per pair/DMA, with thresholds and 5d/10d fitted convergence at the threshold and at the mean qualifying signal. Entry Detail includes all periods and both samples, including actual frequencies and qualifying counts.'),
('Research limitations','No cost model, out-of-sample validation or multiple-testing correction yet. Heatmaps and rankings are descriptive. No pair exclusions.'),
]


CAPTURE_HEAD=['Group','Pair','Period','Sample','DMA','Count','Peak R² horizon','Peak R²','Peak convergence horizon','Peak Conv 2SD bp','5d Conv 2SD bp','10d Conv 2SD bp','5d capture %','10d capture %','Frequency 2SD']
def capture_rows(rows):
    buckets={}
    for r in rows: buckets.setdefault(tuple(r[:5]),{})[r[5]]=r
    out=[]
    for key,d in buckets.items():
        valid=[r for r in d.values() if r[9] is not None and r[9]<0 and r[12] is not None]
        best=max(valid,key=lambda r:(r[12],-r[5])) if valid else None
        positive=[r for r in d.values() if r[19] is not None and r[19]>0]
        peak=max(positive,key=lambda r:(r[19],-r[5])) if positive else None
        a,b=d[5][19],d[10][19]; v=peak[19] if peak else None
        out.append(list(key)+[d[5][6],best[5] if best else None,best[12] if best else None,peak[5] if peak else None,v,a,b,a/v if v is not None and a is not None else None,b/v if v is not None and b is not None else None,d[5][21]])
    return out

def write_book(path,rows,sources,entry):
    wb=xlsxwriter.Workbook(str(path),{'constant_memory':True}); table(wb,'README',['Topic','Definition'],README,{0:31,1:112}); table(wb,'Source Files',['Group','InitialPairs input','DMAStats input'],sources,{0:27,1:47,2:47})
    full=[r for r in rows if r[2]==FULL]; buckets={}
    for r in full: buckets.setdefault(tuple(r[:5]),{})[r[5]]=r
    for sample in ('Common','Maximum'):
        for name,k in [('Signed R2',12),('Beta',9),('Conv 2SD',19),('HAC t',16)]:
            rr=[[g,p,n]+[d[h][k] for h in H] for (g,p,period,s,n),d in buckets.items() if s==sample]
            table(wb,f'{name} {sample}',['Group','Pair','DMA']+[str(h)+'d' for h in H],rr,{0:26,1:22,2:9},{j:('0.00%' if k==12 else '0.00') for j in range(3,3+len(H))},(3,2+len(H)) if k!=9 else None)
    for sample in ('Common','Maximum'):
        for name,k in [('Frequency 1SD',20),('Frequency 2SD',21),('Frequency 3SD',22)]:
            rr=[[g,p,n]+[d[h][k] for h in H] for (g,p,period,s,n),d in buckets.items() if s==sample]
            table(wb,f'{name} {sample}',['Group','Pair','DMA']+[str(h)+'d' for h in H],rr,{0:26,1:22,2:9},{j:'0.00%' for j in range(3,3+len(H))},(3,2+len(H)))
    best=[]; grouped={}
    for r in full:
        if r[3]=='Common' and r[9] is not None and r[9]<0: grouped.setdefault(tuple(r[:2]),[]).append(r)
    for g,p in dict.fromkeys(tuple(r[:2]) for r in rows):
        rr=grouped.get((g,p),[])
        if rr:
            r=max(rr,key=lambda r:r[12]); best.append([g,p,r[4],r[5],r[6],r[9],r[12],r[14],r[19],r[16],r[4] in (DMA[0],DMA[-1]) or r[5] in (H[0],H[-1])]+r[20:23])
        else: best.append([g,p]+[None]*12)
    table(wb,'Best Common',['Group','Pair','DMA','Forward days','Count','Beta','Signed R²','Signal SD bp','2SD convergence bp','HAC t','Grid boundary','Frequency 1SD','Frequency 2SD','Frequency 3SD'],best,{0:26,1:22},{5:'0.00',6:'0.00%',7:'0.00',8:'0.00',9:'0.00',11:'0.00%',12:'0.00%',13:'0.00%'})
    table(wb,'Convergence Capture',CAPTURE_HEAD,capture_rows(rows),{0:26,1:22,2:26,3:14,4:9,5:10},{7:'0.00%',9:'0.00',10:'0.00',11:'0.00',12:'0.00%',13:'0.00%',14:'0.00%'},(12,13))
    # Wide analytical view; detail preserves every historical period and sample.
    entry_buckets={}
    for r in entry:
        if r[2]=='Recent_3Y' and r[3]=='Common':
            entry_buckets.setdefault(tuple(r[:5]),{})[r[6]]=r
    wide_heads=['Group','Pair','DMA','Count']
    measures=[('Threshold bp',7),('5d at threshold bp',13),('10d at threshold bp',14),('5d mean convergence bp',15),('10d mean convergence bp',16)]
    for label,k in measures:
        wide_heads.extend(f'{f}% {label}' for f in TARGET_FREQ)
    wide=[]
    for (g,p,period,sample,n),d in entry_buckets.items():
        wide.append([g,p,n,d[0.05][5]]+[d[f/100][k] for label,k in measures for f in TARGET_FREQ])
    table(wb,'Entry Thresholds',wide_heads,wide,{0:26,1:22,2:9,3:10},{j:'0.00' for j in range(4,len(wide_heads))})
    table(wb,'Entry Detail',ENTRY_HEAD,entry,{0:26,1:22,2:26,3:14,4:9,5:10,6:13,7:14,8:13,9:13,10:17,11:12,12:12,13:19,14:19,15:19,16:19},{6:'0.00%',8:'0.00%',7:'0.00',10:'0.00',11:'0.0000',12:'0.0000',13:'0.00',14:'0.00',15:'0.00',16:'0.00'})
    fmt={7:'yyyy-mm-dd',8:'yyyy-mm-dd',9:'0.0000',10:'0.00',11:'0.00%',12:'0.00%',13:'0.00',14:'0.00',15:'0.00',16:'0.00',18:'0.00',19:'0.00',20:'0.00%',21:'0.00%',22:'0.00%'}
    # Include detailed period results in a single tab (split if Excel row cap is reached).
    for i in range(0,len(rows),1048575): table(wb,'All Stats'+(f' {i//1048575+1}' if i else ''),HEAD,rows[i:i+1048575],{0:26,1:22,2:26,3:14,18:21,19:21},fmt)
    wb.close(); print('Saved',path,flush=True)

def inventory(path,suffix,stack):
    if path.is_file():
        z=stack.enter_context(zipfile.ZipFile(path)); names={}
        for n in z.namelist():
            f=Path(n).name
            if f.endswith(suffix) and not f.startswith(('AAA_','Preview_','~$')):
                if f in names: raise ValueError('Duplicate input '+f)
                names[f]=n
        return {f:(lambda n=n:z.read(n)) for f,n in names.items()}
    return {f.name:f.read_bytes for f in path.glob('*'+suffix) if not f.name.startswith(('AAA_','Preview_','~$'))}

def main():
    here=Path(__file__).resolve().parent; p=argparse.ArgumentParser(); p.add_argument('--initial',type=Path,default=here.parent/'2. Initial Pairs Analysis'); p.add_argument('--dma',type=Path,default=here.parent/'3. DMA Stats'); p.add_argument('--output',type=Path,default=here); p.add_argument('--all',action='store_true'); p.add_argument('--group',default='Sector_Utilities'); a=p.parse_args(); a.output.mkdir(parents=True,exist_ok=True)
    with ExitStack() as stack:
        ii=inventory(a.initial,'_InitialPairs.xlsx',stack); dd=inventory(a.dma,'_DMAStats.xlsx',stack); groups=sorted(f.removesuffix('_InitialPairs.xlsx') for f in ii) if a.all else [a.group]
        if not groups: raise ValueError('No InitialPairs inputs')
        if a.all and set(groups)!={f.removesuffix('_DMAStats.xlsx') for f in dd}: raise ValueError('InitialPairs and DMAStats group inventories differ')
        allrows=[]; sources=[]; allentry=[]
        for g in groups:
            i=g+'_InitialPairs.xlsx'; d=g+'_DMAStats.xlsx'; rr,entry=calculate(g,ii[i](),dd[d]()); src=[g,i,d]; write_book(a.output/(g+'_RegressionStats.xlsx'),rr,[src],entry); allrows.extend(rr); allentry.extend(entry); sources.append(src)
        if a.all: write_book(a.output/'AAA_Stats_RegressionStats.xlsx',allrows,sources,allentry)
if __name__=='__main__': main()
