from pathlib import Path

import pandas as pd
import xlwings as xw


xlsx_folder_suffix = Path("2026-11-21")

pairs = [

('FLJP', 'BBJP'),
('FLJP', 'EWJ'),
('BBJP', 'EWJ'),
('FWONA', 'FWONK'),
('FWONA', 'FWONB'),
('FWONB', 'FWONK'),
('IYM', 'VAW'),
('BND', 'AGG'),
('SCHZ', 'AGG'),
('SPAB', 'AGG'),
('SPBO', 'CORP'),
('USIG', 'CORP'),
('VTC', 'CORP'),
('PCY', 'VWOB'),
('PCY', 'EMB'),
('VWOB', 'EMB'),
('HYG', 'JNK'),
('HYLB', 'JNK'),
('SCYB', 'JNK'),
('SPHY', 'JNK'),
('USHY', 'JNK'),
('SPMB', 'VMBS'),
('SPMB', 'MBB'),
('VMBS', 'MBB'),
('TFI', 'MUB'),
('TFI', 'VTEB'),
('VTEB', 'MUB'),
('PFFD', 'PFF'),
('PGX', 'PFFD'),
('PGX', 'PFF'),


]

xlsx_folder = Path("C:/Users/micha/OneDrive/My Trading Data")

df = pd.DataFrame()

with xw.App(visible=True, add_book=False) as app:
    for pair in pairs:
        str1, str2 = pair
        pair_name = f"{str1}_{str2}"
        workbook_path = xlsx_folder / xlsx_folder_suffix / f"{pair_name}_1.xlsx"

        if not workbook_path.exists():
            print(f"Missing workbook: {workbook_path.name}", flush=True)
            continue

        wb = app.books.open(str(workbook_path))
        try:
            values = (
                wb.sheets["combo threshold"]
                .range("h2:p2")
                .options(ndim=1)
                .value
            )
            df[pair_name] = values
        finally:
            wb.close()

df = df.T
df = df.reset_index(names="pair_name")
output_file = xlsx_folder / xlsx_folder_suffix / "scalar extracts.xlsx"
df.to_excel(output_file, index=False)
print(f"Saved: {output_file}", flush=True)
