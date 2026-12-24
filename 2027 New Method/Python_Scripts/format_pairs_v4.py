"""Format existing V4 workbooks in Initial Pairs Analysis, in place.
Requires openpyxl. Original files are backed up once in Formatting Backups.
"""
from pathlib import Path
from copy import copy
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import argparse
import shutil
import os
import re
from xml.etree import ElementTree as ET
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

PERCENT = '0.00%'
DECIMAL = '0.000000'
WIDTH = 18
NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
REL = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'


def sheet_paths(z):
    import posixpath
    rels = {r.attrib['Id']: r.attrib['Target'] for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
    return {s.attrib['name']: (rels[s.attrib[REL+'id']].lstrip('/') if rels[s.attrib[REL+'id']].startswith('/') else posixpath.normpath('xl/'+rels[s.attrib[REL+'id']]))
            for s in ET.fromstring(z.read('xl/workbook.xml')).find(NS+'sheets')}


def restore_caches(original, edited, final):
    # openpyxl clears cached formula results when saving. Restore them from
    # the original by worksheet name and cell coordinate (formulas unchanged).
    with ZipFile(original) as src, ZipFile(edited) as dst, ZipFile(final, 'w') as out:
        old = sheet_paths(src)
        new = {v:k for k,v in sheet_paths(dst).items()}
        for info in dst.infolist():
            data = dst.read(info.filename)
            name = new.get(info.filename)
            if name in old:
                root = ET.fromstring(src.read(old[name]))
                caches = {c.attrib['r']: (c.attrib.get('t'), c.find(NS+'v')) for c in root.iter(NS+'c') if c.find(NS+'f') is not None}
                if caches:
                    # Use DOM to preserve all namespace prefixes in the new XML.
                    from xml.dom import minidom
                    doc = minidom.parseString(data)
                    for c in doc.getElementsByTagNameNS(NS[1:-1], 'c'):
                        addr = c.getAttribute('r')
                        if addr not in caches or not c.getElementsByTagNameNS(NS[1:-1], 'f'): continue
                        typ, value = caches[addr]
                        if value is None: continue
                        if typ: c.setAttribute('t', typ)
                        elif c.hasAttribute('t'): c.removeAttribute('t')
                        for v in list(c.getElementsByTagNameNS(NS[1:-1], 'v')): c.removeChild(v)
                        v = doc.createElementNS(NS[1:-1], 'v')
                        if value.text is not None: v.appendChild(doc.createTextNode(value.text))
                        c.appendChild(v)
                    data = doc.toxml(encoding='utf-8')
            out.writestr(info, data)


def format_file(path, backup_dir):
    wb = load_workbook(path)
    required = {'README', 'Pair Summary', 'Correlation', 'Cointegration'}
    if not required.issubset(wb.sheetnames):
        raise ValueError('Missing expected V4 summary tabs')
    pairs = []
    for ws in wb.worksheets:
        if ws.title in required | {'Liquidity'}: continue
        headers = [str(ws.cell(1,c).value or '').lower() for c in range(1,9)]
        if not (headers[0]=='date' and all('clean close' in headers[c] for c in (1,4)) and all('clean distrib' in headers[c] for c in (2,5)) and all('log return' in headers[c] for c in (3,6,7))):
            raise ValueError(f'Unexpected pair layout: {ws.title}: {headers}')
        pairs.append(ws)
    if not pairs: raise ValueError('No pair tabs found')
    for ws in pairs:
        for row in ws.iter_rows(min_row=2,max_col=8):
            for i in (1,2,4,5): row[i].number_format = DECIMAL
            for i in (3,6,7): row[i].number_format = PERCENT
    for name in ('Correlation','Cointegration'):
        ws = wb[name]
        # Remove grouped column width definitions before setting equal widths.
        for key in list(ws.column_dimensions): del ws.column_dimensions[key]
        for col in range(1,ws.max_column+1):
            ws.column_dimensions[get_column_letter(col)].width = WIDTH
            cell = ws.cell(1,col)
            alignment = copy(cell.alignment)
            alignment.wrap_text = True
            alignment.horizontal = 'center'
            alignment.vertical = 'center'
            cell.alignment = alignment
        ws.row_dimensions[1].height = 45
        for row in ws.iter_rows(min_row=2,min_col=2):
            for cell in row:
                if cell.value is None or isinstance(cell.value,(int,float)) or cell.data_type=='f':
                    cell.number_format = PERCENT
    if 'Liquidity' in wb.sheetnames: del wb['Liquidity']
    for row in wb['README'].iter_rows(min_row=2,max_col=2):
        if row[0].value == 'Liquidity': row[1].value = 'Deferred to trade economics; no liquidity tab in this workbook.'
    for ws in wb.worksheets: ws.freeze_panes = None
    backup_dir.mkdir(exist_ok=True)
    backup = backup_dir / path.name
    if not backup.exists(): shutil.copy2(path,backup)
    with TemporaryDirectory(dir=path.parent) as tmp:
        edited = Path(tmp)/'edited.xlsx'; final = Path(tmp)/'final.xlsx'
        wb.save(edited); wb.close()
        restore_caches(path,edited,final)
        os.replace(final,path)
    return len(pairs)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder',nargs='?',type=Path,default=Path(__file__).resolve().parent/'Initial Pairs Analysis')
    args = parser.parse_args()
    folder = args.folder.resolve()
    if not folder.is_dir(): parser.error(f'Folder not found: {folder}')
    paths = sorted(p for p in folder.glob('*_V4.xlsx') if not p.name.startswith('~$'))
    if not paths: parser.error(f'No *_V4.xlsx files in {folder}')
    print(f'Folder: {folder}',flush=True)
    failures = []
    for path in paths:
        try: print(f'Formatted: {path.name} ({format_file(path,folder/"Formatting Backups")} pair tabs)',flush=True)
        except Exception as exc:
            failures.append(path.name)
            print(f'FAILED: {path.name}: {exc}',flush=True)
    print(f'Complete: {len(paths)-len(failures)} formatted; {len(failures)} failed.')
    if failures: raise SystemExit(1)


if __name__=='__main__': main()
