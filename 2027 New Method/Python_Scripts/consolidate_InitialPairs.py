"""Refresh only AAA_Stats_InitialPairs.xlsx from existing group summary tabs.
Run from any working directory; defaults to the folder containing this script.
Requires openpyxl. Close the master workbook in Excel before running.
"""
import argparse
from copy import copy
from datetime import datetime
from pathlib import Path
import math
import re
import shutil
import tempfile
from openpyxl import load_workbook
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.utils import get_column_letter

MASTER = 'AAA_Stats_InitialPairs.xlsx'
SUFFIX = '_InitialPairs.xlsx'
MAPPING = {
    'Correlation': ('Correlation', 'Common returns', '0.00%', True),
    'Cointegration': ('Cointegration', 'Common prices', '0.000E+00', False),
    'Pkg Rtn Vol': ('Volatility', 'Common returns', '0.00%', False),
    'Pkg Rtn Sharpe': ('Sharpe Ratio', 'Common returns', '0.0000;-0.0000;0.0000', True),
}
PERIODS = ['2017–2026', 'Full_History', 'Recent_3Y', 'Recent_2Y', 'Recent_1Y',
           'Historical_2018_2020', 'Historical_2021_2023', 'Historical_2024_2026']
STATS = PERIODS + ['Average', 'Best', 'Worst']
BASE = ['Group', 'Pair', 'Observations (full sample)']
SUMMARY_ROWS = {'average', 'best', 'worst'}

def key(value):
    return re.sub(r'[^a-z0-9]', '', str(value).lower())

def header_map(row):
    result = {}
    for i, v in enumerate(row):
        if v is None:
            continue
        k = key(v)
        if k in result:
            raise ValueError(f'Duplicate header: {v}')
        result[k] = i
    return result

def read_rows(ws, required):
    it = iter(ws.values)
    headers = header_map(next(it, ()))
    missing = [h for h in required if key(h) not in headers]
    if missing:
        raise ValueError(f'{ws.title}: missing headers {missing}')
    for row in it:
        yield {h: row[headers[key(h)]] if headers[key(h)] < len(row) else None for h in required}

def number(value, context):
    if value is None or value == '':
        return None
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
        raise ValueError(f'{context}: expected cached numeric value or blank, got {value!r}. Open, recalculate and save the source in Excel.')
    return value

def collect(paths):
    data = {name: [] for name in MAPPING}
    sources = []
    for path in paths:
        group = path.name[:-len(SUFFIX)]
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            counts = {}
            for row in read_rows(wb['Pair Summary'], ['Pair', 'Period', 'Common prices', 'Common returns']):
                if key(row['Period']) != key(PERIODS[0]):
                    continue
                pair = row['Pair']
                if not pair or pair in counts:
                    raise ValueError(f'{path.name}: duplicate or missing full-sample pair {pair!r}')
                counts[pair] = {h: number(row[h], f'{path.name}/{pair}/{h}') for h in ('Common prices', 'Common returns')}
                if any(v is None or v < 0 or int(v) != v for v in counts[pair].values()):
                    raise ValueError(f'{path.name}/{pair}: invalid observation count')
            if not counts:
                raise ValueError(f'{path.name}: no full-sample observations in Pair Summary')
            for dest, (src, count_field, _, _) in MAPPING.items():
                if src not in wb.sheetnames:
                    raise ValueError(f'{path.name}: missing {src} tab; run the individual-workbook statistics script first')
                found = {}
                for row in read_rows(wb[src], ['Pair'] + STATS):
                    pair = row['Pair']
                    if not pair or key(pair) in SUMMARY_ROWS:
                        continue
                    if pair in found or pair not in counts:
                        raise ValueError(f'{path.name}/{src}: duplicate or unexpected pair {pair!r}')
                    values = [number(row[h], f'{path.name}/{src}/{pair}/{h}') for h in STATS]
                    if all(v is None for v in values) and counts[pair][count_field] >= 120:
                        # Cointegration can legitimately be unavailable for every period.
                        if src != 'Cointegration':
                            raise ValueError(f'{path.name}/{src}/{pair}: all statistics blank; check Excel caches')
                    found[pair] = [group, pair, counts[pair][count_field], *values]
                if set(found) != set(counts):
                    raise ValueError(f'{path.name}/{src}: missing pairs {sorted(set(counts)-set(found))}')
                data[dest].extend(found[p] for p in sorted(found, key=str.casefold))
            sources.append([path.name, group, len(counts)])
            print(f'Read {path.name}: {len(counts)} pairs')
        finally:
            wb.close()
    return data, sources

def resize_and_write(ws, canonical_headers, rows, fmt=None, high_good=None):
    # Preserve existing destination headers, their spelling, column order and style.
    old = [c.value for c in ws[1]]
    lookup = {key(h): i for i,h in enumerate(canonical_headers)}
    if not all(key(h) in lookup or key(h) == 'index' for h in old if h is not None):
        raise ValueError(f'{ws.title}: unexpected master headers {old}')
    if not set(lookup).issubset(header_map(old)):
        raise ValueError(f'{ws.title}: missing destination columns')
    headers = [h for h in old if h is not None]
    if len(headers) != len(old):
        raise ValueError(f'{ws.title}: blank header column')
    styles = [copy(ws.cell(2,c)._style) for c in range(1,len(headers)+1)]
    old_end = ws.max_row
    for r, record in enumerate(rows, 2):
        for c,h in enumerate(headers,1):
            cell=ws.cell(r,c)
            cell.value = r-2 if key(h)=='index' else record[lookup[key(h)]]
            if r > old_end:
                cell._style = copy(styles[c-1])
            if key(h)==key('Observations (full sample)'):
                cell.number_format='#,##0'
            elif fmt and key(h) in {key(x) for x in STATS}:
                cell.number_format=fmt
    end = len(rows)+1
    if old_end > end:
        ws.delete_rows(end+1,old_end-end)
    ref=f'A1:{get_column_letter(len(headers))}{end}'
    # The intended Pkg Rtn sheets contain real Excel tables. Keep them and resize.
    for table in ws.tables.values():
        table.ref=ref
        if table.autoFilter is not None:
            table.autoFilter.ref=ref
        table.sortState=None
    if ws.tables:
        ws.auto_filter.ref=None
    elif fmt or ws.auto_filter.ref:
        ws.auto_filter.ref=ref
        ws.auto_filter.sortState=None
    if fmt:
        # Refresh the Average scale only; these master tabs have no other rules.
        # Preserve rules on unrelated ranges.
        avg = get_column_letter(header_map(headers)[key('Average')]+1)
        for item in list(ws.conditional_formatting):
            if any(r.min_col <= header_map(headers)[key('Average')]+1 <= r.max_col for r in item.sqref.ranges):
                del ws.conditional_formatting[str(item.sqref)]
        low,high = ('F8696B','63BE7B') if high_good else ('63BE7B','F8696B')
        if rows:
            ws.conditional_formatting.add(f'{avg}2:{avg}{end}',ColorScaleRule(start_type='min',start_color=low,mid_type='percentile',mid_value=50,mid_color='FFEB84',end_type='max',end_color=high))

def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--folder',type=Path,default=Path(__file__).resolve().parent)
    args=parser.parse_args()
    folder=args.folder.resolve(); master=folder/MASTER
    if not master.is_file():
        raise FileNotFoundError(master)
    paths=sorted((p for p in folder.glob('*'+SUFFIX) if not p.name.startswith('~$') and not p.name.lower().startswith(('aaa_','stats_'))),key=lambda p:p.name.casefold())
    if not paths:
        raise ValueError('No individual InitialPairs workbooks found')
    # Read and validate every source before altering the master.
    data,sources=collect(paths)
    wb=load_workbook(master)
    temp=None
    try:
        for name, (_,_,fmt,high) in MAPPING.items():
            if name not in wb.sheetnames:
                raise ValueError(f'Master missing intended sheet {name!r}')
            resize_and_write(wb[name],BASE+STATS,data[name],fmt,high)
        if 'Source Files' not in wb.sheetnames:
            ws=wb.create_sheet('Source Files'); ws.append(['File name','Group','Pairs'])
        resize_and_write(wb['Source Files'],['File name','Group','Pairs'],sources)
        # These aliases were accidentally created by the previous consolidation script.
        for duplicate in ('Volatility','Sharpe Ratio'):
            if duplicate in wb.sheetnames:
                del wb[duplicate]
        order=list(MAPPING)+['Source Files']
        wb._sheets=[wb[n] for n in order]+[s for s in wb if s.title not in order]
        with tempfile.NamedTemporaryFile(suffix='.xlsx',dir=folder,delete=False) as f:
            temp=Path(f.name)
        wb.save(temp)
        check=load_workbook(temp,read_only=True,data_only=True)
        try:
            for name in MAPPING:
                if check[name].max_row != len(data[name])+1:
                    raise ValueError(f'Output row count mismatch: {name}')
        finally:
            check.close()
        backup=folder/f'AAA_Stats_InitialPairs_backup_{datetime.now():%Y%m%d_%H%M%S_%f}.xlsx'
        shutil.copy2(master,backup)
        temp.replace(master); temp=None
        print(f'Updated {master.name}: {len(sources)} source files, {len(data["Correlation"])} pairs on each of four tabs.')
        print(f'Backup: {backup.name}')
    finally:
        wb.close()
        if temp is not None and temp.exists():
            temp.unlink()

if __name__=='__main__':
    main()
