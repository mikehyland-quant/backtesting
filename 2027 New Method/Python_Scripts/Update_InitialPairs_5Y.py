"""Add Recent_5Y to existing InitialPairs workbooks and their AAA summary.
Save in 2. Initial Pairs Analysis; run with Python. Requires numpy, statsmodels, lxml.
Daily worksheets (including cached return formulas) are copied byte-for-byte.
"""
from pathlib import Path
from datetime import datetime
from copy import deepcopy
import argparse, io, re, zipfile, posixpath, shutil, math
import numpy as np
from lxml import etree as ET
from statsmodels.tsa.stattools import coint

NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
Q=lambda s:f'{{{NS}}}{s}'
RID='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
PER='Recent_5Y'
METRICS={'Correlation':0,'Cointegration':1,'Volatility':2,'Sharpe Ratio':3,'Pkg Rtn Vol':2,'Pkg Rtn Sharpe':3}
LOWER={1,2}
EPOCH=datetime(1899,12,30)
def colnum(s):
    n=0
    for c in s: n=n*26+ord(c)-64
    return n
def colname(n):
    s=''
    while n: n,r=divmod(n-1,26); s=chr(65+r)+s
    return s
def cells(row): return {colnum(re.match(r'[A-Z]+',c.get('r')).group()):c for c in row.findall(Q('c'))}
def val(c,ss):
    if c is None: return None
    t=c.get('t'); v=c.findtext(Q('v'))
    if t=='inlineStr': return ''.join(c.itertext())
    if v is None or t=='e': return None
    if t=='s': return ss[int(v)]
    if t in ('str','b'): return v or None
    return float(v)
def setval(c,v):
    for ch in list(c): c.remove(ch)
    c.attrib.pop('t',None)
    if v is None or isinstance(v,(float,np.floating)) and not np.isfinite(v): return
    if isinstance(v,str):
        c.set('t','inlineStr'); ET.SubElement(ET.SubElement(c,Q('is')),Q('t')).text=v
    else: ET.SubElement(c,Q('v')).text=str(float(v))
def rows(root): return list(root.find(Q('sheetData')).findall(Q('row')))
def values(row,ss): return {i:val(c,ss) for i,c in cells(row).items()}
def ensure(row,cc,j):
    if j not in cc:
        c=ET.Element(Q("c"),r=f"{colname(j)}{row.get('r')}")
        style=next((x.get("s") for i,x in cc.items() if i>1 and x.get("s")),None)
        if style: c.set("s",style)
        later=next((x for i,x in sorted(cc.items()) if i>j),None)
        row.insert(list(row).index(later) if later is not None else len(row),c); cc[j]=c
    return cc[j]
def shiftref(s,k):
    return re.sub(r'(\$?)([A-Z]+)(\$?\d+)',lambda m:m[1]+colname(colnum(m[2])+(colnum(m[2])>=k))+m[3],s)
def renumber(root):
    rr=rows(root); mx=1
    for i,row in enumerate(rr,1):
        row.set('r',str(i)); cc=cells(row)
        for j,c in cc.items(): c.set('r',f'{colname(j)}{i}')
        if cc: row.set('spans',f'1:{max(cc)}'); mx=max(mx,max(cc))
    ref=f'A1:{colname(mx)}{len(rr)}'
    root.find(Q('dimension')).set('ref',ref)
    af=root.find(Q('autoFilter'))
    if af is not None: af.set('ref',ref)
def sheetpaths(z):
    rel={r.get('Id'):r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
    return {s.get('name'):(rel[s.get(RID)].lstrip('/') if rel[s.get(RID)].startswith('/') else posixpath.normpath('xl/'+rel[s.get(RID)])) for s in ET.fromstring(z.read('xl/workbook.xml')).find(Q('sheets'))}
def strings(z):
    return [''.join(t.text or '' for t in si.iter(Q('t'))) for si in ET.fromstring(z.read('xl/sharedStrings.xml'))] if 'xl/sharedStrings.xml' in z.namelist() else []
def root(z,p): return ET.fromstring(z.read(p))
def serialize(r): return ET.tostring(r,encoding='UTF-8',xml_declaration=True,standalone=True)
def patchzip(src,changes):
    out=io.BytesIO()
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(out,'w') as zout:
        for info in zin.infolist(): zout.writestr(info,changes.get(info.filename,zin.read(info.filename)))
    return out.getvalue()

def calculate(data,start,end):
    a=data[(data[:,0]>=start)&(data[:,0]<=end)]
    pm=np.isfinite(a[:,[1,4]]).all(1)&(a[:,[1,4]]>0).all(1)
    rm=np.isfinite(a[:,[3,6,7]]).all(1)
    if len(rm): rm[0]=False # same first-return exclusion as existing README
    prices=a[pm][:,[1,4]]; returns=a[rm][:,[3,6,7]]
    np_,nr=len(prices),len(returns); corr=eg=p=vol=sh=None
    if nr>=120:
        if np.std(returns[:,0])>0 and np.std(returns[:,1])>0: corr=np.corrcoef(returns[:,0],returns[:,1])[0,1]
        sd=np.std(returns[:,2],ddof=1); vol=sd*np.sqrt(252)
        if sd>0: sh=np.mean(returns[:,2])/sd*np.sqrt(252)
    status='OK' if np_>=120 and nr>=120 else 'Insufficient observations'
    if np_>=120:
        ix=np.flatnonzero(pm)
        if ix[-1]-ix[0]+1!=np_: status='Internal price gaps prevent EG'
        else:
            eg,p,_=coint(np.log(prices[:,0]),np.log(prices[:,1]),trend='c',autolag='aic')
            if not np.isfinite(eg): eg=None
    return (np_,nr,corr,eg,p,status),(corr,p,vol,sh)

def aggregate(v,metric):
    v=[x for x in v if isinstance(x,(float,int,np.floating)) and np.isfinite(x)]
    if not v: return [None]*3
    return [np.mean(v),min(v) if metric in LOWER else max(v),max(v) if metric in LOWER else min(v)]

def wide(r,ss,metric,lookup,master=False):
    rr=rows(r); h=values(rr[0],ss); k=next(i for i,v in h.items() if v=='Recent_3Y'); already=PER in h.values()
    if already: k=next(i for i,v in h.items() if v==PER)
    else:
        for row in rr:
            cc=cells(row); new=deepcopy(cc[k]) if k in cc else ET.Element(Q('c'))
            for j,c in sorted(cc.items(),reverse=True):
                if j>=k: c.set('r',f'{colname(j+1)}{row.get("r")}')
            new.set('r',f'{colname(k)}{row.get("r")}')
            row.insert(list(row).index(cc[k]) if k in cc else len(row),new)
        for node in r.iter():
            if node.tag in (Q('conditionalFormatting'),Q('selection')):
                for attr in ('sqref','activeCell'):
                    if attr in node.attrib: node.set(attr,shiftref(node.get(attr),k))
            if node.tag==Q('col'):
                lo,hi=int(node.get('min')),int(node.get('max'))
                if lo>k: node.set('min',str(lo+1))
                if hi>=k: node.set('max',str(hi+1))
    setval(cells(rr[0])[k],PER); h=values(rr[0],ss)
    avg=next(i for i,v in h.items() if v=='Average'); first=4 if master else 2
    pairrows=[]; totals=[]
    for row in rr[1:]:
        cc=cells(row); v=values(row,ss)
        if not master and v.get(1) in ('Average','Best','Worst'): totals.append(row); continue
        key=(v[1],v[2]) if master else v[1]
        if key not in lookup: raise ValueError(f'Missing pair {key}')
        setval(cc[k],lookup[key][metric]); v=values(row,ss)
        for j,x in enumerate(aggregate([v.get(i) for i in range(first,avg)],metric),avg): setval(ensure(row,cc,j),x)
        pairrows.append(row)
    for row in totals:
        cc=cells(row); label=val(cc[1],ss); idx=['Average','Best','Worst'].index(label)
        for j in range(first,avg): setval(ensure(row,cc,j),aggregate([values(p,ss).get(j) for p in pairrows],metric)[idx])
    renumber(r)

def update_group(path):
    changes={}; result={}
    with zipfile.ZipFile(path) as z:
        ss=strings(z); sp=sheetpaths(z); ps=root(z,sp['Pair Summary']); sd=ps.find(Q('sheetData')); rr=rows(ps)
        for row in rr[1:]:
            v=values(row,ss)
            if v.get(5)==PER: sd.remove(row)
        for row in list(rows(ps))[1:]:
            v=values(row,ss)
            if v.get(5)!='Recent_3Y': continue
            pair=v[1]; end=v[7]; year=(EPOCH+__import__('datetime').timedelta(days=end)).year
            start=(datetime(year-4,1,1)-EPOCH).days
            data=[]
            for dr in rows(root(z,sp[pair]))[1:]:
                dv=values(dr,ss)
                if isinstance(dv.get(1),(float,int)): data.append([dv.get(j) if isinstance(dv.get(j),(int,float)) else None for j in range(1,9)])
            data=np.array(data,float)
            summary,metrics=calculate(data,start,end); result[pair]=metrics
            new=deepcopy(row); cc=cells(new)
            for j,x in zip([5,6,7,8,9,10,11,12,13],[PER,start,end,*summary]):
                if j not in cc:
                    cc[j]=ET.SubElement(new,Q('c'),r=f'{colname(j)}{new.get("r")}')
                setval(ensure(row,cc,j),x)
            sd.insert(list(sd).index(row),new)
        renumber(ps); changes[sp['Pair Summary']]=serialize(ps)
        for name in ('Correlation','Cointegration','Volatility','Sharpe Ratio'):
            r=root(z,sp[name]); wide(r,ss,METRICS[name],result); changes[sp[name]]=serialize(r)
        r=root(z,sp['README']); rr=rows(r)
        for row in rr:
            cc=cells(row)
            if val(cc.get(1),ss)=='Periods':
                setval(cc[2],'Full_History starts 2018; recent periods use calendar years. Recent_5Y starts Jan 1 of end year minus four (2022 for 2026 data); Recent_3Y and Historical_2024_2026 duplicate for 2026 inputs. Averages retain all nine periods.')
        changes[sp['README']]=serialize(r)
    return patchzip(path,changes),result

def update_master(path,lookup):
    changes={}
    with zipfile.ZipFile(path) as z:
        ss=strings(z); sp=sheetpaths(z)
        for name in ('Correlation','Cointegration','Pkg Rtn Vol','Pkg Rtn Sharpe'):
            r=root(z,sp[name]); wide(r,ss,METRICS[name],lookup,True); changes[sp[name]]=serialize(r)
    return patchzip(path,changes)

def main():
    p=argparse.ArgumentParser(description=__doc__); p.add_argument('--directory',type=Path,default=Path(__file__).resolve().parent); p.add_argument('--summary',default='AAA_Stats_InitialPairs.xlsx'); a=p.parse_args()
    folder=a.directory; master=folder/a.summary
    if not master.exists(): raise FileNotFoundError(f'Summary not found: {master}; use --summary with its exact filename')
    files=sorted(f for f in folder.glob('*_InitialPairs.xlsx') if not f.name.startswith(('AAA_','~$')))
    if not files: raise ValueError('No group files found')
    staged={}; lookup={}
    for f in files:
        data,stats=update_group(f); staged[f]=data
        group=f.stem.removesuffix('_InitialPairs'); lookup.update({(group,k):v for k,v in stats.items()}); print(group,len(stats),'pairs',flush=True)
    staged[master]=update_master(master,lookup)
    backup=folder/'backup_before_Recent5Y'; backup.mkdir(exist_ok=True)
    for f,data in staged.items():
        if not (backup/f.name).exists(): shutil.copy2(f,backup/f.name)
        tmp=f.with_suffix('.xlsx.tmp'); tmp.write_bytes(data); tmp.replace(f)
    print(f'Updated {len(files)} group files and {master.name}; {len(lookup)} pairs. Backups: {backup}')
if __name__=='__main__': main()
