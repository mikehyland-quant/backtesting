"""Run from DMAStats: python Generate_DMAStats.py [--all]. Requires numpy and xlsxwriter."""
import argparse, io, re, zipfile, xml.etree.ElementTree as ET
from pathlib import Path
import numpy as np
import xlsxwriter
DMA=(3,5,10,15,20,30,40,60,90,180,270)
TARGET_FREQ=(5,10,15,20,25,30,40,50)
THRESHOLD_HEADERS=[f"Threshold {f}% (bp)" for f in TARGET_FREQ]
EXCEED_HEADERS=[f"Actual exceedance {f}%" for f in TARGET_FREQ]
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

def signals(p,d,n):
    m=np.full(len(p),np.nan); x=m.copy()
    valid=np.isfinite(p).all(1)&(p>0).all(1)&np.isfinite(d).all(1)
    for t in range(n,len(p)):
        if not valid[t-n:t+1].all(): continue
        cash=np.vstack((np.zeros(2),np.cumsum(d[t-n+1:t+1],axis=0)))
        v=p[t-n:t+1]+cash
        if (v<=0).any(): continue
        m[t]=np.mean(v[:-1,1]/v[:-1,0]); x[t]=10000*np.log(m[t]*v[-1,0]/v[-1,1])
    return m,x

def frequencies(x):
    """Historical fraction strictly outside zero-centered k times sample SD."""
    if len(x)<2: return [None]*3
    sd=np.std(x,ddof=1)
    if not np.isfinite(sd) or sd<=0: return [None]*3
    return [float(np.mean(np.abs(x)>k*sd)) for k in (1,2,3)]

def empirical_thresholds(x):
    if not len(x): return [None]*16
    a=np.abs(x)
    q=np.percentile(a,[100-f for f in TARGET_FREQ])
    return q.tolist()+[float(np.mean(a>t)) for t in q]

def stats(m,x):
    if not len(x): return [None]*36
    ml,mh=np.min(m),np.max(m); m5,m95=np.percentile(m,[5,95]); xl,xh=np.min(x),np.max(x); x5,x95=np.percentile(x,[5,95])
    return [ml,mh,mh/ml-1,m5,m95,m95/m5-1,xl,xh,xh-xl,x5,x95,x95-x5,np.std(x,ddof=1) if len(x)>1 else None,np.mean(x),np.median(x),np.mean(abs(x)),np.percentile(abs(x),90)]+frequencies(x)+empirical_thresholds(x)

def clean(v):
    return None if v is None or isinstance(v,(float,np.floating)) and not np.isfinite(v) else v.item() if isinstance(v,np.generic) else v

def table(wb,name,headers,rows,formats=None,widths=None,boolean_cols=()):
    s=wb.add_worksheet(name)
    header=wb.add_format({'bold':True,'font_color':'white','bg_color':'#17365D','text_wrap':True,'valign':'vcenter'})
    s.set_row(0,30); s.write_row(0,0,headers,header)
    for j in range(len(headers)):
        fmt=wb.add_format({'num_format':formats[j]}) if formats and j in formats else None
        s.set_column(j,j,(widths or {}).get(j,16),fmt)
    if name == 'Methodology':
        import textwrap
        wrap=wb.add_format({'text_wrap':True,'valign':'top'})
        for j in range(len(headers)):
            s.set_column(j,j,(widths or {}).get(j,16),wrap)
    for i,r in enumerate(rows,1):
        if name == 'Methodology':
            lines=max(len(textwrap.wrap(str(v),width=max(8,int((widths or {}).get(j,16)*0.9)))) for j,v in enumerate(r))
            s.set_row(i,max(30,15*lines+5))
        s.write_row(i,0,[bool(v) if j in boolean_cols else clean(v) for j,v in enumerate(r)])
    if rows: s.autofilter(0,0,len(rows),len(headers)-1)
    return s

def build(data,source,out):
    sheets=read_source(data); periods={}
    for r in sheets['Pair Summary'][1:]:
        if r.get('A') and r.get('E') and isinstance(r.get('F'),(int,float)) and isinstance(r.get('G'),(int,float)):
            periods.setdefault(r['A'],[]).append((r['E'],r['F'],r['G']))
    if not periods: raise ValueError(f'{source}: no Pair Summary periods found')
    for pair, per in periods.items():
        five=[(start,end) for name,start,end in per if name=='Recent_5Y']
        if len(five)!=1 or five[0]!=(44562,46356):
            raise ValueError(f'{source}: {pair} missing or incorrect Recent_5Y (2022-01-01 through 2026-11-30); update InitialPairs first')
    wb=xlsxwriter.Workbook(str(out), {"constant_memory":True}); allstats=[]; daily=[]
    table(wb,'Methodology',['Topic','Definition'],[
        ['Recent_5Y','January 1, 2022 through November 30, 2026, inherited from InitialPairs Pair Summary. Prior observations remain available for DMA initialization. For fixed-income ETFs, emphasize this and shorter recent periods; full history retains March 2020 stress context. All nine periods are retained in detailed statistics.'],
        ['Frequency 1SD / 2SD / 3SD','Percentage of valid package prices strictly outside +/- k times sample SD (k=1, 2, 3), measured from zero, not the sample mean. Normal zero-centered benchmarks: 31.73%, 4.55%, 0.27%. Blank if fewer than two observations or zero/undefined SD. Full-period SD is descriptive, not a live entry threshold. Consecutive qualifying dates count separately; not trade frequency.'],
        ['Empirical entry thresholds','Threshold = percentile (100 minus target frequency) of absolute package prices in basis points, using linear interpolation. Targets: 5%, 10%, 15%, 20%, 25%, 30%, 40%, 50%. Actual exceedance = fraction strictly above threshold; ties and small samples can cause differences. Empty samples are blank. These are descriptive signal frequencies, not actual time invested or trades. For backtesting, calibrate thresholds using prior information only.'],
        ['Common Sample (daily flag)','TRUE: valid scalar and package price calculations are available for all 11 DMA lengths on this date. FALSE: at least one DMA length is unavailable.'],
        ['Maximum Available Sample','All valid observations for the individual DMA within the selected historical period.'],
        ['Common Sample (statistics)','Only dates with valid calculations for all 11 DMA lengths within the pair and selected period. Identical dates across DMAs; not necessarily across pairs.'],
        ['Common Sample example','2,491 consecutive valid daily observations yield 2,221 common signal dates because the 270 DMA requires 270 preceding observations.'],
        ['Summary comparison sample','Principal comparison tabs in AAA_Stats_DMAStats.xlsx use the Common Sample. Maximum sample results are retained for supporting analysis.'],
      ['Source',source],['DMA grid',', '.join(map(str,DMA))],['Orientation','A = first symbol; B = second symbol; B numeraire.'],['Local cash','Anchor t-N; exclude anchor dividend; accumulate through each observation, including current date.'],['Scalar','Arithmetic mean of adjusted B/A over t-N through t-1.'],['Package','10000 * ln(scalar * adjusted A / adjusted B).'],['Eligibility','Require valid positive closes and numeric distributions for all N+1 consecutive source rows; no filling.'],['Maximum','All valid signals for that DMA within source Pair Summary period boundaries.'],['Common','Intersection of valid signal dates across all 11 DMAs, within each pair and period.'],['Subperiods','Initialize from preceding history, then restrict signal dates to exact source period boundaries.'],['SD','Sample standard deviation, not annualized.'],['Percentiles','Linear interpolation (Excel PERCENTILE.INC equivalent).'],['Output','Calculated numeric snapshots; rerun script to regenerate. No source modifications.'] ],widths={0:23,1:105})
    for pair,per in periods.items():
        if pair not in sheets: raise ValueError('Missing pair tab '+pair)
        rows=sheets[pair]; h=rows[0]; a,b=pair.split('_',1)
        if [h.get(k) for k in 'ABCEF']!=['Date',a+' Clean Close',a+' Clean Distrib',b+' Clean Close',b+' Clean Distrib']: raise ValueError(f'Unexpected header {pair}: {h}')
        r=[r for r in rows[1:] if isinstance(r.get('A'),(float,int))]; dates=np.array([r['A'] for r in r]);
        if np.any(np.diff(dates)<=0): raise ValueError('Date order '+pair)
        p=np.array([[r.get('B'),r.get('E')] for r in r],float); d=np.array([[r.get('C'),r.get('F')] for r in r],float)
        series=[signals(p,d,n) for n in DMA]; common=np.logical_and.reduce([np.isfinite(x) for m,x in series])
        for n,(m,x) in zip(DMA,series):
            idx=np.flatnonzero(np.isfinite(x)); checks=idx[::max(1,len(idx)//12)]
            for t in checks:
                v=np.array([p[s]+np.sum(d[t-n+1:s+1],axis=0) for s in range(t-n,t+1)])
                mm=sum(v[:-1,1]/v[:-1,0])/n; xx=10000*np.log(mm*v[-1,0]/v[-1,1]); assert np.isclose(m[t],mm,rtol=1e-12) and np.isclose(x[t],xx,atol=1e-8)
                if not np.any(d[t-n+1:t+1]): assert np.isclose(m[t],np.mean(p[t-n:t,1]/p[t-n:t,0]))
            for period,start,end in per:
                for sample in ('Maximum','Common'):
                    mask=np.isfinite(x)&(dates>=start)&(dates<=end)
                    if sample=='Common': mask &= common
                    ds=dates[mask]; allstats.append([pair,n,period,sample,len(ds),ds[0] if len(ds) else None,ds[-1] if len(ds) else None]+stats(m[mask],x[mask]))
        matrix=np.column_stack([dates,p[:,0],d[:,0],p[:,1],d[:,1],common.astype(int)]+[v for mx in series for v in mx]); daily.append((pair,matrix))
        print(pair,'valid common',sum(common),flush=True)
    base=['Pair','DMA','Period','Sample']; widths={0:19,2:26,3:14}; groups=[('Observations',[4,5,6],['Count','First signal','Last signal']),('Scalar Range',[7,8,9],['Min','Max','Range %']),('Scalar Pct Range',[10,11,12],['P5','P95','Range %']),('Package Range',[13,14,15],['Min (bp)','Max (bp)','Range (bp)']),('Package Pct Range',[16,17,18],['P5 (bp)','P95 (bp)','Range (bp)']),('Package SD',[19],['SD (bp)']),('Package Mean',[20],['Mean (bp)']),('Package Median',[21],['Median (bp)']),('Package Abs',[22,23],['Mean abs (bp)','P90 abs (bp)']),('Frequency',[24,25,26],['Frequency 1SD','Frequency 2SD','Frequency 3SD']),('Entry Thresholds',list(range(27,43)),THRESHOLD_HEADERS+EXCEED_HEADERS)]
    for name,idx,heads in groups:
        fmt={j+4:('yyyy-mm-dd' if k in (5,6) else '0' if k==4 else '0.00%' if k in (9,12,24,25,26) or 35<=k<43 else '0.000000' if k<13 else '0.00') for j,k in enumerate(idx)}
        table(wb,name,base+heads,[r[:4]+[r[k] for k in idx] for r in allstats],fmt,widths)
    for pair,matrix in daily:
        a,b=pair.split('_',1); heads=['Date',a+' Clean Close',a+' Clean Distrib',b+' Clean Close',b+' Clean Distrib','Common Sample']+[f'{label} {n}' for n in DMA for label in ('Scalar','Package bp')]
        fmt={0:'yyyy-mm-dd',**{j:'0.000000' for j in range(1,5)},5:'0',**{j:('0.000000' if j%2==0 else '0.00') for j in range(6,len(heads))}}
        table(wb,pair,heads,matrix.tolist(),fmt,boolean_cols=(5,))
    wb.close(); print('Saved',out,flush=True)
    for r in allstats:
        if r[2]=='2017–2026' and r[3]=='Common' and r[1] in (3,10,60,270): print('SD',r[0],r[1],r[4],r[19],flush=True)

    return allstats

def consolidate(results,out):
    """Wide analytical comparisons; retain all detailed statistics for audit."""
    wb=xlsxwriter.Workbook(str(out), {'constant_memory':True})
    full='2017–2026'
    headers=['Group','Pair','DMA','Period','Sample','Count','First signal','Last signal','Scalar min','Scalar max','Scalar range %','Scalar P5','Scalar P95','Scalar percentile range %','Package min bp','Package max bp','Package range bp','Package P5 bp','Package P95 bp','Package percentile range bp','Package SD bp','Package mean bp','Package median bp','Mean absolute bp','P90 absolute bp','Frequency 1SD','Frequency 2SD','Frequency 3SD']+THRESHOLD_HEADERS+EXCEED_HEADERS
    rows=[[source.replace('_InitialPairs.xlsx','')]+r for source,rr in results for r in rr]
    lookup={(r[0],r[1],r[2],r[3],r[4]):r for r in rows}
    pairs=list(dict.fromkeys((r[0],r[1]) for r in rows))
    periods=list(dict.fromkeys(r[3] for r in rows))
    def get(g,p,n,k,period=full,sample='Common'):
        r=lookup.get((g,p,n,period,sample)); return r[k] if r is not None else None
    def vals(g,p,k,period=full,sample='Common'):
        return [get(g,p,n,k,period,sample) for n in DMA]
    def ratio(a,b): return a/b if a is not None and b not in (None,0) else None
    def median(v):
        v=[x for x in v if x is not None and np.isfinite(x)]
        return float(np.median(v)) if v else None
    def heat(sh,first,last,count):
        if count:
            for c in range(first,last+1):
                sh.conditional_format(1,c,count,c,{'type':'3_color_scale','min_color':'#DDEBF7','mid_color':'#FFFFFF','max_color':'#F4D4A1'})
    basewidth={0:26,1:22,2:16,**{i:12 for i in range(3,15)}}
    metrics=[('Package SD',20,'0.00'),('Package Pct Range',19,'0.00'),('Scalar Range',10,'0.00%'),('Scalar Pct Range',13,'0.00%'),('Package Abs Mean',23,'0.00'),('Package Abs P90',24,'0.00'),('Frequency 1SD',25,'0.00%'),('Frequency 2SD',26,'0.00%'),('Frequency 3SD',27,'0.00%')]
    for name,k,fmt in metrics:
        rr=[[g,p,get(g,p,270,5)]+vals(g,p,k) for g,p in pairs]
        unit=' (%)' if fmt=='0.00%' else ' (bp)'
        sh=table(wb,name,['Group','Pair','Common observations']+[str(n)+' DMA'+unit for n in DMA],rr,{2:'0',**{i:fmt for i in range(3,14)}},basewidth)
        heat(sh,3,13,len(rr))
    rr=[[g,p,n,get(g,p,n,5)]+[get(g,p,n,k) for k in range(28,36)] for g,p in pairs for n in DMA]
    sh=table(wb,'Entry Thresholds',['Group','Pair','DMA','Common observations']+THRESHOLD_HEADERS,rr,{3:'0',**{i:'0.00' for i in range(4,12)}},{0:26,1:22,2:10,3:18,**{i:16 for i in range(4,12)}})
    heat(sh,4,11,len(rr))
    rr=[r[:6]+r[28:44] for r in rows]
    table(wb,'Threshold Detail',['Group','Pair','DMA','Period','Sample','Count']+THRESHOLD_HEADERS+EXCEED_HEADERS,rr,{5:'0',**{i:'0.00' for i in range(6,14)},**{i:'0.00%' for i in range(14,22)}},{0:26,1:22,2:10,3:26,4:14,5:12,**{i:17 for i in range(6,22)}})
    rr=[[g,p,get(g,p,270,5)]+vals(g,p,20)+[ratio(get(g,p,270,20),get(g,p,10,20))] for g,p in pairs]
    sh=table(wb,'Dispersion Growth',['Group','Pair','Common observations']+[str(n)+' DMA SD (bp)' for n in DMA]+['270 / 10 SD'],rr,{2:'0',**{i:'0.00' for i in range(3,15)}},basewidth)
    heat(sh,14,14,len(rr))
    hist=[p for p in periods if p.startswith('Historical_')]
    rr=[]
    for g,p in pairs:
        for n in DMA:
            v=[get(g,p,n,20,period) for period in hist]; counts=[get(g,p,n,5,period) for period in hist]
            valid=[x for x in v if x is not None]
            stability=ratio(max(valid),min(valid)) if len(valid)==len(hist) and len(valid)>1 else None
            rr.append([g,p,n]+v+[stability]+counts)
    h=len(hist)
    sh=table(wb,'Historical Stability',['Group','Pair','DMA']+[p.replace('Historical_','')+' SD (bp)' for p in hist]+['Max / min SD']+[p.replace('Historical_','')+' count' for p in hist],rr,{**{i:'0.00' for i in range(3,4+h)},**{i:'0' for i in range(4+h,4+2*h)}},{0:26,1:22,2:10})
    heat(sh,3+h,3+h,len(rr))
    fv={frozenset(x.split('/')) for x in ['FCOM/VOX','FDIS/VCR','FSTA/VDC','FENY/VDE','FNCL/VFH','FHLC/VHT','FIDU/VIS','FMAT/VAW','FREL/VNQ','FTEC/VGT','FUTY/VPU']}
    sector=[(g,p) for g,p in pairs if g.startswith('Sector_')]
    def cls(p): return 'Fidelity/Vanguard candidate' if frozenset(p.split('_')) in fv else 'Other sector pair (unverified)'
    rr=[[g,p,cls(p),get(g,p,270,5)]+vals(g,p,20)+[ratio(get(g,p,270,20),get(g,p,10,20))] for g,p in sector]
    table(wb,'Same Index',['Group','Pair','Benchmark grouping (provisional)','Common observations']+[str(n)+' DMA SD (bp)' for n in DMA]+['270 / 10 SD'],rr,{3:'0',**{i:'0.00' for i in range(4,16)}},{0:26,1:22,2:34,3:16})
    cohorts=[(g,[(gg,p) for gg,p in pairs if gg==g]) for g in dict.fromkeys(g for g,p in pairs)]+[('Entire universe',pairs)]
    if sector:
        cohorts += [(label,[(g,p) for g,p in sector if cls(p)==label]) for label in ('Fidelity/Vanguard candidate','Other sector pair (unverified)')]
    rr=[]
    for label,pp in cohorts:
        rr.append([label,len(pp),sum(get(g,p,270,5) not in (None,0) for g,p in pp)]+[median([get(g,p,n,20) for g,p in pp]) for n in DMA]+[median([ratio(get(g,p,270,20),get(g,p,10,20)) for g,p in pp])])
    sh=table(wb,'Group Summary',['Group / cohort','Total pairs','Common eligible pairs']+[str(n)+' DMA median SD (bp)' for n in DMA]+['Median 270 / 10 SD'],rr,{1:'0',2:'0',**{i:'0.00' for i in range(3,15)}},{0:36,1:12,2:16,**{i:14 for i in range(3,15)}})
    heat(sh,3,14,len(rr))
    rr=[[g,p,period,sample]+vals(g,p,5,period,sample) for g,p in pairs for period in periods for sample in ('Common','Maximum') if (g,p,DMA[0],period,sample) in lookup]
    table(wb,'Observations',['Group','Pair','Period','Sample']+[str(n)+' DMA count' for n in DMA],rr,{i:'0' for i in range(4,15)},{0:26,1:22,2:26,3:14,**{i:12 for i in range(4,15)}})
    table(wb,'Source Files',['Input workbook','Output workbook','Pairs'],[[s,s.replace('_InitialPairs.xlsx','_DMAStats.xlsx'),len({r[0] for r in rr})] for s,rr in results],widths={0:45,1:45,2:12})
    table(wb,'Methodology',['Topic','Definition'],[
        ['Recent_5Y','January 1, 2022 through November 30, 2026, inherited from InitialPairs Pair Summary. Prior observations remain available for DMA initialization. For fixed-income ETFs, emphasize this and shorter recent periods; full history retains March 2020 stress context. All nine periods are retained in detailed statistics.'],
        ['Frequency 1SD / 2SD / 3SD','Percentage of valid package prices strictly outside +/- k times sample SD (k=1, 2, 3), measured from zero, not the sample mean. Normal zero-centered benchmarks: 31.73%, 4.55%, 0.27%. Blank if fewer than two observations or zero/undefined SD. Full-period SD is descriptive, not a live entry threshold. Consecutive qualifying dates count separately; not trade frequency.'],
        ['Empirical entry thresholds','Threshold = percentile (100 minus target frequency) of absolute package prices in basis points, using linear interpolation. Targets: 5%, 10%, 15%, 20%, 25%, 30%, 40%, 50%. Actual exceedance = fraction strictly above threshold; ties and small samples can cause differences. Empty samples are blank. These are descriptive signal frequencies, not actual time invested or trades. For backtesting, calibrate thresholds using prior information only.'],
        ['Common Sample (daily flag)','TRUE: valid scalar and package price calculations are available for all 11 DMA lengths on this date. FALSE: at least one DMA length is unavailable.'],
        ['Maximum Available Sample','All valid observations for the individual DMA within the selected historical period.'],
        ['Common Sample (statistics)','Only dates with valid calculations for all 11 DMA lengths within the pair and selected period. Identical dates across DMAs; not necessarily across pairs.'],
        ['Common Sample example','2,491 consecutive valid daily observations yield 2,221 common signal dates because the 270 DMA requires 270 preceding observations.'],
        ['Summary comparison sample','Principal comparison tabs in AAA_Stats_DMAStats.xlsx use the Common Sample. Maximum sample results are retained for supporting analysis.'],
        ['Principal comparison tabs','Common sample within each pair, all 11 DMA lengths, 2017–2026 source period. Different pairs can have different histories.'],['DMA grid',', '.join(map(str,DMA))],['Package units','Basis points; sample SD, not annualized.'],['Scalar ranges','Maximum/minimum minus one, or P95/P5 minus one.'],['Full local cash','Anchor t-N; exclude anchor dividend; include dividends through each observation. Scalar = mean adjusted B/A over prior N observations.'],['Package price','10,000 × ln(scalar × adjusted A / adjusted B).'],['Dispersion Growth','270 DMA SD divided by 10 DMA SD. Blank if denominator unavailable or zero.'],['Historical Stability','Common-sample SD by inherited non-overlapping Historical periods; max/min only when all periods have valid SD and min > 0.'],['Same Index','Fidelity/Vanguard sector pairs are candidate same-index relationships per research discussion; historical benchmarks not independently verified. Other sector pairs are not confirmed different-index.'],['Group Summary','Equal-weight median across pairs with available statistic, not pooled observation-level statistics. Median ratio uses pair-level ratios.'],['Observations','Maximum and Common counts by pair, period and DMA. Full dates and all statistics retained in All Stats.'],['Missing values','Blank indicates unavailable, not zero. Heatmaps are descriptive per column; high or low is not inherently preferable.'],['Source Files','Only files actually processed in this run. Pilot output covers only selected group.']],widths={0:28,1:120})
    fmts={5:'0',6:'yyyy-mm-dd',7:'yyyy-mm-dd',**{i:'0.000000' for i in (8,9,11,12)},**{i:'0.00%' for i in (10,13)},**{i:'0.00' for i in range(14,25)},**{i:'0.00%' for i in range(25,28)},**{i:'0.00' for i in range(28,36)},**{i:'0.00%' for i in range(36,44)}}
    table(wb,'All Stats',headers,rows,fmts,{0:26,1:22,3:26})
    wb.close(); print('Saved',out,flush=True)

def main():
    here=Path(__file__).resolve().parent; ap=argparse.ArgumentParser(); ap.add_argument('--input',type=Path,default=here.parent/'2. Initial Pairs Analysis'); ap.add_argument('--output',type=Path,default=here); ap.add_argument('--all',action='store_true'); ap.add_argument('--group',default='Sector_Utilities'); args=ap.parse_args(); args.output.mkdir(parents=True,exist_ok=True)
    results=[]
    if args.input.is_file() and args.input.suffix.lower()=='.zip':
        with zipfile.ZipFile(args.input) as z:
            for name in sorted(z.namelist()):
                f=Path(name).name
                if f.endswith('_InitialPairs.xlsx') and not f.startswith('AAA_') and (args.all or f==args.group+'_InitialPairs.xlsx'): results.append((f,build(z.read(name),f,args.output/f.replace('_InitialPairs.xlsx','_DMAStats.xlsx'))))
    else:
        files=sorted(f for f in args.input.glob('*_InitialPairs.xlsx') if not f.name.startswith(('AAA_','~$'))) if args.all else [args.input/(args.group+'_InitialPairs.xlsx')]
        if not files: raise FileNotFoundError(args.input)
        for f in files: results.append((f.name,build(f.read_bytes(),f.name,args.output/f.name.replace('_InitialPairs.xlsx','_DMAStats.xlsx'))))
    if not results: raise ValueError('No matching input workbooks')
    consolidate(results,args.output/('AAA_Stats_DMAStats.xlsx' if args.all else f'Preview_{args.group}_DMAStats.xlsx'))
if __name__=='__main__': main()
