"""Refresh all InitialPairs workbooks and consolidate four statistical tables.

Save this script in Initial Pairs Analysis and run:
    python recalc_InitialPairs_AllStats.py
If multiple master workbooks exist, use --master Stats_InitialPairs.xlsx.
Use --check-only to validate inputs without writing files.
Dependencies: openpyxl, numpy, pandas, statsmodels, lxml.

Package return = Sym1 log total return - Sym2 log total return.
Volatility = sample standard deviation of daily package returns * sqrt(252).
Sharpe Ratio = daily mean / daily sample standard deviation * sqrt(252),
using zero benchmark (signed dollar-neutral return differential, no fees,
financing or trading signals). No absolute-value transformation.
Volatility Best = lowest; Sharpe Best = highest. These are descriptive
conventions, not a ranking of mean-reversion trading opportunities.
Average = unweighted average of the existing eight window statistics,
including overlapping/duplicate windows, as in previous workbooks.
"""
import os
# Avoid BLAS thread oversubscription during repeated Engle-Granger tests.
for name in ('OPENBLAS_NUM_THREADS', 'MKL_NUM_THREADS', 'OMP_NUM_THREADS'):
    os.environ[name] = '1'
import argparse
import math
import shutil
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path
from statistics import mean
from copy import deepcopy
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.utils import get_column_letter
from statsmodels.tsa.stattools import coint
from lxml import etree

MIN_OBS = 120
RED, YELLOW, GREEN = 'FFF8696B', 'FFFFEB84', 'FF63BE7B'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
Q = lambda name: f'{{{NS}}}{name}'
SUMMARY_HEADERS = ('Pair','Sym1','Sym2','Economic relationship','Period','Start','End',
                   'Common prices','Common returns','Correlation','EG statistic','EG p-value','Status')
RESERVED = {'Average', 'Best', 'Worst'}
METRICS = (('Correlation', 2, True), ('Cointegration', 4, False),
           ('Volatility', 6, False), ('Sharpe Ratio', 7, True))
TRADING_DAYS = 252
RISK_FREE_DAILY = 0.0
REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PACKAGE_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'



def number(x):
    return x is not None and isinstance(x, (int, float, np.number)) and not isinstance(x, bool) and math.isfinite(x)


def daily_data(ws, a, b):
    rows = iter(ws.values)
    expected = ('Date', f'{a} Clean Close', f'{a} Clean Distrib', f'{a} Log Return',
                f'{b} Clean Close', f'{b} Clean Distrib', f'{b} Log Return', 'Package Log Return')
    if tuple(next(rows)[:8]) != expected:
        raise ValueError(f'{ws.title}: unexpected daily headers')
    records = []
    for row in rows:
        if row[0] is None:
            continue
        values = []
        for close, cash in ((row[1], row[2]), (row[4], row[5])):
            if close in (None, '') and cash in (None, ''):
                values.extend((np.nan, np.nan))
            elif not number(close) or not number(cash) or close <= 0 or close + cash <= 0:
                raise ValueError(f'{ws.title}, {row[0]}: invalid clean price/distribution')
            else:
                values.extend((float(close), float(cash)))
        records.append((pd.Timestamp(row[0]), *values))
    d = pd.DataFrame(records, columns=['Date','a','da','b','db']).set_index('Date')
    if d.empty or not d.index.is_unique or not d.index.is_monotonic_increasing:
        raise ValueError(f'{ws.title}: invalid date grid')
    for sym in ('a','b'):
        d['r'+sym] = np.log((d[sym] + d['d'+sym]) / d[sym].shift(1))
    return d


def statistics(d, start, end):
    q = d.loc[pd.Timestamp(start):pd.Timestamp(end)]
    prices = q[['a','b']].dropna()
    returns = q.iloc[1:][['ra','rb']].dropna()
    n, nr = len(prices), len(returns)
    corr = returns.corr().iloc[0,1] if nr >= MIN_OBS else np.nan
    stat = p = np.nan
    status = 'OK'
    if n < MIN_OBS or nr < MIN_OBS:
        status = 'Insufficient observations'
    elif n != len(q.loc[prices.index[0]:prices.index[-1]]):
        status = 'Internal price gap; EG not run'
    else:
        try:
            stat, p, _ = coint(np.log(prices.a), np.log(prices.b), trend='c', autolag='aic')
            if not np.isfinite(stat):
                status = 'Non-finite EG statistic; inspect near-collinearity'
        except (ValueError, np.linalg.LinAlgError) as exc:
            status = f'EG failed: {exc}'
    pkg = returns.ra - returns.rb
    sd = pkg.std(ddof=1) if nr >= MIN_OBS else np.nan
    vol = sd * math.sqrt(TRADING_DAYS) if number(sd) else None
    sharpe = ((pkg.mean() - RISK_FREE_DAILY) / sd * math.sqrt(TRADING_DAYS)
              if number(sd) and sd > 0 else None)
    return (n, nr, float(corr) if number(corr) else None,
            float(stat) if number(stat) else None, float(p) if number(p) else None, status,
            float(vol) if number(vol) else None, float(sharpe) if number(sharpe) else None)


def summarize(values, high_good):
    v = [float(x) for x in values if number(x)]
    if not v:
        return (None, None, None)
    lo, hi = min(v), max(v)
    return mean(v), hi if high_good else lo, lo if high_good else hi


def prepare(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = list(wb['Pair Summary'].values)
        if tuple(rows[0][:13]) != SUMMARY_HEADERS:
            raise ValueError('Unexpected Pair Summary headers')
        cache, results, summary = {}, {}, {}
        for r, row in enumerate(rows[1:], 2):
            pair, a, b, _, period, start, end = row[:7]
            if pair is None:
                continue
            if (pair, period) in results:
                raise ValueError(f'Duplicate pair/period: {pair}, {period}')
            if pair not in cache:
                cache[pair] = daily_data(wb[pair], a, b)
            v = statistics(cache[pair], start, end)
            results[pair, period] = v
            for c, value in enumerate(v[:6], 8):
                summary[f'{get_column_letter(c)}{r}'] = value
        patches = {'Pair Summary': (summary, None, None)}
        master_rows = {name: [] for name, _, _ in METRICS}
        group_name = path.name.removesuffix('_InitialPairs.xlsx')
        for name, metric, high in METRICS:
            grid = list(wb[name if name in ('Correlation','Cointegration') else 'Correlation'].values)
            header = grid[0]
            if header[0] != 'Pair' or tuple(header[9:12]) != ('Average','Best','Worst'):
                raise ValueError(f'{name}: unexpected headers')
            periods = header[1:9]
            pairs = [(r, row[0]) for r, row in enumerate(grid[1:], 2) if row[0] and row[0] not in RESERVED]
            if set(p for _, p in pairs) != set(cache) or len(pairs) != len(cache):
                raise ValueError(f'{name}: pair list mismatch')
            if [r for r, _ in pairs] != list(range(2, len(pairs)+2)):
                raise ValueError(f'{name}: pair rows not contiguous')
            if set(results) != {(pair, period) for _, pair in pairs for period in periods}:
                raise ValueError(f'{name}: period list mismatch')
            patch = {}
            for r, pair in pairs:
                vals = [results[pair, period][metric] for period in periods]
                aggregate = list(summarize(vals, high))
                count = results[pair, periods[0]][0 if name == 'Cointegration' else 1]
                master_rows[name].append([group_name, pair, count] + vals + aggregate)
                for c, val in enumerate(vals + aggregate, 2):
                    patch[f'{get_column_letter(c)}{r}'] = val
            group = {row[0]: r for r, row in enumerate(grid[1:], 2) if row[0] in RESERVED}
            if set(group) != RESERVED:
                raise ValueError(f'{name}: missing group summary rows')
            for c, period in enumerate(periods, 2):
                vals = [results[pair, period][metric] for _, pair in pairs]
                for label, val in zip(('Average','Best','Worst'), summarize(vals, high)):
                    patch[f'{get_column_letter(c)}{group[label]}'] = val
            # Keep group-level J:L blank, as in the existing workbooks.
            for r in group.values():
                for c in 'JKL':
                    patch[f'{c}{r}'] = None
            patches[name] = (patch, f'J2:J{len(pairs)+1}' if name in ('Correlation','Cointegration') else None, high)
        return patches, len(cache), list(periods), master_rows
    finally:
        wb.close()


def set_cell(root, addr, value):
    rownum = int(''.join(filter(str.isdigit, addr)))
    row = root.find(f'.//{Q("sheetData")}/{Q("row")}[@r="{rownum}"]')
    if row is None:
        raise ValueError(f'Missing worksheet row {rownum}')
    cell = row.find(f'{Q("c")}[@r="{addr}"]')
    if cell is None:
        if value is None:
            return
        cell = etree.Element(Q('c'), r=addr)
        # Reuse corresponding column style from the first data row if available.
        col = ''.join(filter(str.isalpha, addr))
        exemplar = root.find(f'.//{Q("c")}[@r="{col}2"]')
        if exemplar is not None and exemplar.get('s') is not None:
            cell.set('s', exemplar.get('s'))
        def colnum(ref):
            n = 0
            for x in filter(str.isalpha, ref): n = n*26 + ord(x)-64
            return n
        for i, other in enumerate(row):
            if other.tag == Q('c') and colnum(other.get('r')) > colnum(addr):
                row.insert(i, cell)
                break
        else:
            row.append(cell)
    for child in list(cell):
        if child.tag in (Q('f'), Q('v'), Q('is')):
            cell.remove(child)
    cell.attrib.pop('t', None)
    if value is None:
        return
    if isinstance(value, str):
        cell.set('t','inlineStr')
        etree.SubElement(etree.SubElement(cell,Q('is')),Q('t')).text = value
    else:
        etree.SubElement(cell,Q('v')).text = str(value)


def update_scale(root, target, high_good):
    # Existing rules in the supplied files cover only the Average pair cells.
    # Refuse to silently discard any unrelated overlapping conditional formatting.
    for cf in list(root.findall(Q('conditionalFormatting'))):
        if cf.get('sqref') == target:
            root.remove(cf)
        elif any('J' in ref for ref in cf.get('sqref','').split()):
            raise ValueError(f'Unexpected existing conditional formatting: {cf.get("sqref")}')
    priority = max([int(x.get('priority','0')) for x in root.iter(Q('cfRule'))]+[0])+1
    cf = etree.Element(Q('conditionalFormatting'), sqref=target)
    rule = etree.SubElement(cf,Q('cfRule'),type='colorScale',priority=str(priority))
    cs = etree.SubElement(rule,Q('colorScale'))
    etree.SubElement(cs,Q('cfvo'),type='min',val='0')
    etree.SubElement(cs,Q('cfvo'),type='percentile',val='50')
    etree.SubElement(cs,Q('cfvo'),type='max',val='0')
    for color in ((RED,YELLOW,GREEN) if high_good else (GREEN,YELLOW,RED)):
        etree.SubElement(cs,Q('color'),rgb=color)
    later = {'dataValidations','hyperlinks','printOptions','pageMargins','pageSetup','headerFooter',
             'rowBreaks','colBreaks','customProperties','cellWatches','ignoredErrors','smartTags',
             'drawing','legacyDrawing','legacyDrawingHF','picture','oleObjects','controls','webPublishItems','tableParts','extLst'}
    for i, child in enumerate(root):
        if etree.QName(child).localname in later:
            root.insert(i,cf)
            break
    else:
        root.append(cf)


def xml_bytes(root):
    return etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def patch_workbook(source, destination, patches):
    # Targeted OOXML update: leave daily sheets and cached Excel formulas unchanged.
    with zipfile.ZipFile(source) as zin, zipfile.ZipFile(destination, 'w', compression=zipfile.ZIP_DEFLATED) as zout:
        book = etree.fromstring(zin.read('xl/workbook.xml'))
        rels = etree.fromstring(zin.read('xl/_rels/workbook.xml.rels'))
        ct = etree.fromstring(zin.read('[Content_Types].xml'))
        sheets = book.find(Q('sheets'))
        targets = {r.get('Id'): r.get('Target') for r in rels}
        def path_for(target):
            return target.lstrip('/') if target.startswith('/') else 'xl/' + target
        mapping = {sh.get('name'): path_for(targets[sh.get(f'{{{REL_NS}}}id')]) for sh in sheets}
        template = zin.read(mapping['Correlation'])
        ps_root = etree.fromstring(zin.read(mapping['Pair Summary']))
        sharpe_style_cell = ps_root.find(f'.//{Q("c")}[@r="K2"]')
        sharpe_style = sharpe_style_cell.get('s', '0') if sharpe_style_cell is not None else '0'
        added = {}
        for name in ('Volatility', 'Sharpe Ratio'):
            if name in mapping:
                continue
            used = set(zin.namelist()) | set(added)
            n = 1
            while f'xl/worksheets/sheet{n}.xml' in used:
                n += 1
            path = f'xl/worksheets/sheet{n}.xml'
            sid = max(int(sh.get('sheetId')) for sh in sheets) + 1
            j = 1
            while f'rId{j}' in targets:
                j += 1
            rid = f'rId{j}'
            targets[rid] = f'worksheets/sheet{n}.xml'
            sh = etree.Element(Q('sheet'), name=name, sheetId=str(sid))
            sh.set(f'{{{REL_NS}}}id', rid)
            sheets.append(sh)
            etree.SubElement(rels, f'{{{PACKAGE_REL_NS}}}Relationship', Id=rid,
                             Type=REL_NS+'/worksheet', Target=targets[rid])
            etree.SubElement(ct, f'{{{CT_NS}}}Override', PartName='/'+path,
                             ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
            mapping[name] = path
            added[path] = template
        patch_by_path = {mapping[name]: (name, changes) for name, changes in patches.items()}
        def transform(path, content):
            if path not in patch_by_path:
                return content
            name, (changes, target, high) = patch_by_path[path]
            root = etree.fromstring(content)
            for addr, value in changes.items():
                set_cell(root, addr, value)
            if target:
                update_scale(root, target, high)
            else:
                if name in ('Volatility', 'Sharpe Ratio'):
                    # Clone the table layout, but do not imply desirability with a new color scale.
                    for cf in list(root.findall(Q('conditionalFormatting'))):
                        root.remove(cf)
                    if name == 'Sharpe Ratio':
                        for cell in root.iter(Q('c')):
                            addr = cell.get('r','')
                            if addr in changes:
                                cell.set('s', sharpe_style)
                # Pair Summary is otherwise left unchanged.
            return xml_bytes(root)
        meta = {'xl/workbook.xml': xml_bytes(book),
                'xl/_rels/workbook.xml.rels': xml_bytes(rels),
                '[Content_Types].xml': xml_bytes(ct)}
        for item in zin.infolist():
            content = meta.get(item.filename)
            if content is None:
                content = transform(item.filename, zin.read(item.filename))
            zout.writestr(item, content)
        for path, content in added.items():
            zout.writestr(path, transform(path, content))


def refresh_master(master, destination, periods, consolidated, sources):
    # Small consolidated workbook: retain any existing unrelated sheets.
    wb = load_workbook(master)
    headers = ['index', 'Group', 'Pair', 'Observations (full sample)', *periods,
               'Average', 'Best', 'Worst']
    for name, _, high in METRICS:
        if name in wb.sheetnames:
            pos = wb.sheetnames.index(name)
            del wb[name]
            ws = wb.create_sheet(name, pos)
        else:
            ws = wb.create_sheet(name)
        ws.append(headers)
        for i, row in enumerate(consolidated[name]):
            ws.append([i, *row])
        for cell in ws[1]:
            cell.font = Font(bold=True, color='000000')
            cell.fill = PatternFill('solid', fgColor='DCE6F1')
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.row_dimensions[1].height = 42
        for i, width in enumerate([9, 29, 22, 19] + [18]*11, 1):
            ws.column_dimensions[get_column_letter(i)].width = width
        for row in ws.iter_rows(min_row=2, min_col=5, max_col=15):
            for cell in row:
                cell.number_format = '0.000' if name == 'Sharpe Ratio' else ('0.000E+00' if name == 'Cointegration' else '0.00%')
        ws.auto_filter.ref = ws.dimensions
        if name in ('Correlation','Cointegration') and ws.max_row > 1:
            colors = (RED, YELLOW, GREEN) if high else (GREEN, YELLOW, RED)
            ws.conditional_formatting.add(f'M2:M{ws.max_row}', ColorScaleRule(
                start_type='min', start_color=colors[0], mid_type='percentile',
                mid_value=50, mid_color=colors[1], end_type='max', end_color=colors[2]))
    # Rebuild the source inventory (one line per actual contributing workbook).
    source_names = [n for n in wb.sheetnames if n.casefold().replace(' ', '').replace('_','') in
                    {'sources','sourcefiles','files','inputfiles','filelist','filenames'}]
    if len(source_names) > 1:
        raise ValueError(f'Multiple source-list tabs: {source_names}')
    name = source_names[0] if source_names else 'Source Files'
    if name in wb.sheetnames:
        pos = wb.sheetnames.index(name)
        del wb[name]
        ws = wb.create_sheet(name, pos)
    else:
        ws = wb.create_sheet(name)
    ws.append(['File name','Group','Pairs'])
    for filename, count in sources:
        ws.append([filename, filename.removesuffix('_InitialPairs.xlsx'), count])
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', fgColor='DCE6F1')
    ws.column_dimensions['A'].width = 55
    ws.column_dimensions['B'].width = 32
    ws.column_dimensions['C'].width = 12
    # Document the calculations in cell comments, without introducing an extra statistics tab.
    from openpyxl.comments import Comment
    wb['Volatility']['M1'].comment = Comment('Annualized sample standard deviation of daily package log returns, sqrt(252). Best = lowest; Worst = highest. Average across existing windows, not a pooled volatility.', 'Methodology')
    wb['Sharpe Ratio']['M1'].comment = Comment('Signed annualized mean / sample standard deviation of daily package log returns, sqrt(252); zero benchmark, no trading signals, costs or financing. Average across existing windows.', 'Methodology')
    wb.save(destination)
    wb.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--folder', type=Path, default=Path(__file__).resolve().parent)
    parser.add_argument('--master', type=Path, help='Existing consolidated workbook; relative paths are relative to --folder')
    parser.add_argument('--check-only', action='store_true', help='Calculate and validate without writing')
    args = parser.parse_args()
    folder = args.folder.resolve()
    if args.master:
        master = args.master if args.master.is_absolute() else folder/args.master
    else:
        master = folder / 'AAA_Stats_InitialPairs.xlsx'
    if not master.is_file():
        parser.error(f'Master workbook not found: {master}')
    files = sorted(p for p in folder.glob('*_InitialPairs.xlsx')
                   if p.resolve() != master.resolve() and not p.name.startswith(('AAA_Stats_', 'Stats_', '~$')))
    if not files:
        parser.error(f'No group *_InitialPairs.xlsx files in {folder}')
    consolidated = {name: [] for name, _, _ in METRICS}
    prepared = []
    sources = []
    periods = None
    for source in files:
        print(f'Calculating {source.name} ...', flush=True)
        patches, count, labels, rows = prepare(source)
        if periods is None:
            periods = labels
        elif labels != periods:
            raise ValueError(f'{source.name}: incompatible statistical periods')
        for name in consolidated:
            consolidated[name].extend(rows[name])
        sources.append((source.name, count))
        prepared.append((source, patches))
        print(f'  {count} pairs', flush=True)
    total = sum(count for _, count in sources)
    for name, rows in consolidated.items():
        if len(rows) != total or len({(r[0], r[1]) for r in rows}) != total:
            raise ValueError(f'{name}: consolidated count or duplicates mismatch')
    if args.check_only:
        print(f'Checked: {len(files)} workbooks, {total} pairs, four statistics. No files modified.')
        return
    backup = folder / ('InitialPairs_backup_' + datetime.now().strftime('%Y%m%d_%H%M%S_%f'))
    backup.mkdir()
    # Stage all results before replacing any original workbook.
    with tempfile.TemporaryDirectory(prefix='InitialPairs_stage_', dir=folder) as temp:
        stage = Path(temp)
        for source, patches in prepared:
            target = stage/source.name
            patch_workbook(source, target, patches)
            with zipfile.ZipFile(target) as check:
                if check.testzip() is not None:
                    raise ValueError(f'{source.name}: ZIP integrity check failed')
        refresh_master(master, stage/master.name, periods, consolidated, sources)
        with zipfile.ZipFile(stage/master.name) as check:
            if check.testzip() is not None:
                raise ValueError('Master ZIP integrity check failed')
        for source in files + [master]:
            shutil.copy2(source, backup/source.name)
        try:
            for source in files + [master]:
                os.replace(stage/source.name, source)
        except Exception:
            for source in files + [master]:
                shutil.copy2(backup/source.name, source)
            raise
    print(f'Complete: {len(files)} workbooks, {total} pairs, four statistical tables.')
    print(f'Master updated: {master}')
    print(f'Original files backed up to: {backup}')

if __name__ == '__main__':
    main()
