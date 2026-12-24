"""Build preliminary Industry_CleanData using native Microsoft Excel (Windows)."""
import csv, io, math, re, zipfile
from datetime import date, timedelta
from pathlib import Path
import win32com.client as win32

FOLDER = Path(__file__).resolve().parent
ZIP_FILE = FOLDER / 'Industry_RawData.zip'
if not ZIP_FILE.exists(): ZIP_FILE = Path.home() / 'Downloads' / ZIP_FILE.name
TEMPLATE = FOLDER / 'AAA_CleanData_Template.xlsx'
if not TEMPLATE.exists(): TEMPLATE = FOLDER / 'AAA_CleanData_Template(1).xlsx'
OUTPUT = FOLDER / 'Industry_CleanData.xlsx'
SYMBOLS = sorted('BBH FTXR IBB IEO IEZ IHE ITA ITB IYT KBE KRE LEN OIH PJP PKB PPA PXE SMH SOXX'.split() + ['LEN B','MOG A','MOG B'])
CORP = {'LEN','LEN B','MOG A','MOG B'}
N=2491; LAST=N+1; EPOCH=date(1899,12,30)
HEADERS=['Date','IBKR Close','Issuer Distribution Amt','Yahoo Stock Split','Yahoo Open','Yahoo High','Yahoo Low','Yahoo Close','Yahoo Volume','Yahoo Dividend','Yahoo Cap Gains','Yahoo Adj Close']
def number(s):
    if not s.strip(): return None
    x=float(s)
    if not math.isfinite(x): raise ValueError(f'Nonfinite number: {s}')
    return x

def source(s):
    if s in CORP: return 'Corporate history pending event verification'
    if s in {'PPA','PKB','PXE','PJP'}: return 'Invesco'
    if s in {'KBE','KRE'}: return 'State Street'
    if s in {'BBH','OIH','SMH'}: return 'VanEck'
    if s=='FTXR': return 'First Trust'
    return 'iShares'

def serial(d): return (d-EPOCH).days

def main():
    if OUTPUT.exists(): raise FileExistsError(f'Rename existing output first: {OUTPUT}')
    if not TEMPLATE.is_file(): raise FileNotFoundError(TEMPLATE)
    data={}
    with zipfile.ZipFile(ZIP_FILE) as z:
        for s in SYMBOLS:
            with z.open(s+'.csv') as f:
                rd=csv.reader(io.TextIOWrapper(f,encoding='utf-8-sig',newline=''))
                if next(rd)!=HEADERS: raise ValueError(f'{s}: header mismatch')
                rows=[]
                for r in rd:
                    if len(r)!=12: raise ValueError(f'{s}: malformed row')
                    rows.append((date.fromisoformat(r[0]),tuple(number(x) for x in r[1:])))
                ds=[d for d,_ in rows]
                if len(ds)!=N or ds!=sorted(set(ds)): raise ValueError(f'{s}: date grid error')
                data[s]=rows
    excel=win32.DispatchEx('Excel.Application'); wb=None
    try:
        excel.Visible=False; excel.DisplayAlerts=False; excel.ScreenUpdating=False; excel.EnableEvents=False
        wb=excel.Workbooks.Open(str(TEMPLATE),UpdateLinks=0,ReadOnly=True)
        excel.Calculation=-4135
        base=wb.Worksheets('Symbol_Template'); val=wb.Worksheets('Validations'); audit=wb.Worksheets('Distribution Audit')
        if wb.Date1904 or list(base.Range('A1:L1').Value2[0])!=HEADERS: raise ValueError('Template mismatch')
        master=[EPOCH+timedelta(days=int(x[0])) for x in base.Range(f'A2:A{LAST}').Value2]
        if master[0]!=date(2017,1,3) or master[-1]!=date(2026,11,30): raise ValueError('Unexpected dates')
        for s,rows in data.items():
            if [d for d,_ in rows]!=master: raise ValueError(f'{s}: exact template date grid mismatch')
        original=[val.Cells(r,2).Formula for r in range(3,26)]
        if not all(isinstance(f,str) and f.startswith('=') for f in original): raise ValueError('Validation layout mismatch')
        base.Rows(f'{LAST+1}:2522').Delete()
        desc=wb.Worksheets('Column Descriptions'); desc.Rows('40:16385').Delete()
        eligible={}; first_seen={}; events=[]
        for s in SYMBOLS:
            print('Populating',s,flush=True)
            base.Copy(After=wb.Worksheets(wb.Worksheets.Count)); ws=wb.Worksheets(wb.Worksheets.Count); ws.Name=s
            values=tuple(v for _,v in data[s]); ws.Range(f'B2:L{LAST}').Value2=values
            live=[i for i,v in enumerate(values) if (v[0] or 0)>0 or (v[6] or 0)>0]
            if not live: raise ValueError(f'{s}: no price history')
            first=live[0]; start=first+60 if first else 0
            if start>=N: raise ValueError(f'{s}: no eligible data')
            eligible[s]=start; first_seen[s]=first
            if start:
                ws.Range(f'AI2:AJ{start+1}').ClearContents(); ws.Range(f'AK2:AK{start+1}').Value2=False
                if first: ws.Range(f'AL2:AL{first+1}').Value2='Pre-inception.'
                ws.Range(f'AL{first+2}:AL{start+1}').Value2='Seasoning period.'
            for i,(d,v) in enumerate(data[s]):
                c,div,cg=v[1],v[8],v[9]
                if any(x is not None and x!=0 for x in (c,div,cg)):
                    events.append((s,i+2,d,c,div,cg,i>=start))
            ws.Activate(); excel.ActiveWindow.FreezePanes=False
        for j,s in enumerate(SYMBOLS,2):
            col=chr(64+j); val.Range('B1:B32').Copy(Destination=val.Range(f'{col}1:{col}32'))
            val.Columns(col).ColumnWidth=val.Columns('B').ColumnWidth; val.Cells(1,j).Value2=s
            first=first_seen[s]; start=eligible[s]; val.Cells(2,j).Value2=serial(master[start])
            for r,f in enumerate(original,3):
                # Quote share-class sheet names and avoid double quotes on already quoted refs.
                f=f.replace("'Symbol_Template'!", "'"+s+"'!").replace('Symbol_Template!',"'"+s+"'!")
                f=re.sub(r'(?<![A-Za-z0-9_!:])(?P<d>\$?)B(?=\$?\d+\b)',lambda m:m.group('d')+col,f)
                val.Cells(r,j).Formula=f
            val.Cells(28,j).Value2=f'Initial price date {master[first]:%m/%d/%Y}. Standard seasoning applied.' if first else 'None'
            if first: val.Cells(29,j).Value2=serial(master[first])
            else: val.Cells(29,j).ClearContents()
            val.Cells(30,j).Value2=serial(master[start]); val.Cells(31,j).Value2=start-first
            val.Cells(32,j).Value2=sum(any(x is not None and x!=0 for x in (v[1],v[8],v[9])) for _,v in data[s][first:start])
        val.Range('B28:W28').HorizontalAlignment=-4108
        audit.Range('A2:L157').ClearContents(); end=len(events)+1
        if end>157:
            audit.Range('A2:L2').Copy(); audit.Range(f'A158:L{end}').PasteSpecial(Paste=-4122)
        records=[]; formulas=[]
        for k,(s,r,d,c,div,cg,ok) in enumerate(events,2):
            status='Corporate amount/ex-date unverified' if s in CORP else 'Not reconciled'
            note='Pending corporate primary-source verification' if s in CORP else 'Pending issuer/Yahoo and split-basis reconciliation'
            records.append((s,serial(d),div,cg,None,None,c,None,source(s),status,note,'Eligible' if ok else 'Excluded'))
            formulas.append((f'=IF(ISNUMBER(\'{s}\'!AJ{r}),\'{s}\'!AJ{r},"")',f'=IF(ISNUMBER(E{k}),E{k}-SUM(C{k}:D{k}),"")'))
        if records:
            audit.Range(f'A2:L{end}').Value2=tuple(records); audit.Range(f'E2:F{end}').Formula=tuple(formulas)
        try:
            if audit.AutoFilterMode:
                audit.AutoFilterMode = False
            audit.Range(f'A1:L{max(2,end)}').AutoFilter()
        except Exception as exc:
            print(f'Distribution Audit: AutoFilter skipped: {exc}', flush=True)
        base.Delete()
        wb.Worksheets('README').Range('B11').Value2=('Preliminary industry build; ETF issuer values as supplied, split basis not reconciled. Corporate cash amounts and ex-dates remain unverified; issuer cells blank on Yahoo corporate distribution dates, zero elsewhere provisional. LEN corporate actions and MOG B liquidity require review. No manual overrides approved. FTXR March 2021 no Yahoo distribution; September 2020 retained; December 2026 excluded.')
        for ws in wb.Worksheets:
            ws.Activate(); excel.ActiveWindow.FreezePanes=False
        val.Activate(); excel.Calculation=-4105; excel.CalculateFullRebuild()
        for j,s in enumerate(SYMBOLS,2):
            ws=wb.Worksheets(s)
            if tuple(x[0] for x in ws.Range(f'A2:A{LAST}').Value2)!=tuple(map(serial,master)): raise ValueError(f'{s}: date import mismatch')
            for i,(got,(_,want)) in enumerate(zip(ws.Range(f'B2:L{LAST}').Value2,data[s]),2):
                for a,b in zip(got,want):
                    if a is None or b is None:
                        if a is not None or b is not None: raise ValueError(f'{s}: blank mismatch row {i}')
                    elif not math.isclose(a,b,rel_tol=1e-14,abs_tol=1e-14): raise ValueError(f'{s}: value mismatch row {i}')
            for r in range(3,26):
                f=val.Cells(r,j).Formula
                if '#REF!' in f or 'Symbol_Template' in f: raise ValueError(f'{s}: validation formula error')
            if val.Cells(4,j).Value2!=N-eligible[s]: raise ValueError(f'{s}: eligible count mismatch')
            print(s,'verified',flush=True)
        wb.SaveAs(str(OUTPUT),FileFormat=51)
        print(f'Saved: {OUTPUT}\nPreliminary only; reconciliation pending.')
    finally:
        if wb is not None: wb.Close(SaveChanges=False)
        excel.Quit()

if __name__=='__main__': main()
