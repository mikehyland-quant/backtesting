from pathlib import Path

import pandas as pd
import xlwings as xw


xlsx_folder_suffix = Path("2026-11-19")

pairs = [

('BSCQ', 'IBDR'),
('BSCR', 'IBDS'),
('BSCS', 'IBDT'),
('BSCT', 'IBDU'),
('BSCU', 'IBDV'),
('BSCV', 'IBDW'),
('BSCW', 'IBDX'),
('BSCX', 'IBDY'),
('BSCY', 'IBDZ'),
('BSCZ', 'IBCA'),
('BSJQ', 'IBHF'),
('BSJR', 'IBHG'),
('BSJS', 'IBHH'),
('BSJT', 'IBHI'),
('BSJU', 'IBHJ'),
('BSJV', 'IBHK'),
('BSJW', 'IBHL'),
('BSMQ', 'IBMO'),
('BSMR', 'IBMP'),
('BSMS', 'IBMQ'),
('BSMT', 'IBMR'),
('BSMU', 'IBMS'),
('BSMV', 'IBMT'),
('BSGR', 'IBTH'),
('BSGT', 'IBTJ'),
('BSTS', 'IBTI'),
('BSTU', 'IBTK'),
('BSTV', 'IBTL'),

]

xlsx_folder = Path("C:/Users/micha/OneDrive/My Trading Data")

df = pd.DataFrame()

with xw.App(visible=True, add_book=False) as app:
    for pair in pairs:
        str1, str2 = pair
        pair_name = f"{str1}_{str2}"
        workbook_path = xlsx_folder / xlsx_folder_suffix / f"{pair_name}_2.xlsx"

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
output_file = xlsx_folder / xlsx_folder_suffix / "scalar extracts.xlsx"
df.to_excel(output_file, index=False)
print(f"Saved: {output_file}", flush=True)
