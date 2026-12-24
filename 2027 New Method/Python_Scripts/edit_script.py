
from pathlib import Path
from copy import copy
from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.workbook.properties import CalcProperties

# ==================================================
# USER INPUTS
# ==================================================

folder = Path(
    r"C:\Users\micha\git-projects\backtesting\2027 New Method\Clean Data"
)

template_file = folder / "Corp_NonLiberty_CleanData.xlsx"
input_file = folder / "Region_EuropeEurozone_CleanData.xlsx"
output_file = folder / "Region_EuropeEurozone_CleanData_Updated.xlsx"

symbols = ["BBEU", "EZU", "FEZ", "IEUR", "IEV", "VGK"]

header_row = 1
first_data_row = 2
last_column = 38

admin_tabs = {
    "README",
    "DISTRIBUTION AUDIT",
    "COLUMN DESCRIPTIONS",
    "VALIDATIONS"
}

# ==================================================
# CHECK FILES
# ==================================================

for file in [template_file, input_file]:
    if not file.exists():
        raise FileNotFoundError(f"File not found: {file}")

# ==================================================
# LOAD WORKBOOKS
# ==================================================

print("Loading template workbook...")

template_wb = load_workbook(template_file)

print("Loading target workbook...")

target_wb = load_workbook(input_file)

# Identify representative instrument tab.

template_tabs = [
    ws for ws in template_wb.worksheets
    if ws.title.upper() not in admin_tabs
    and ws.max_column >= last_column
]

if not template_tabs:
    raise ValueError("No suitable template instrument tab found.")

template_ws = template_tabs[0]

print(f"Template tab: {template_ws.title}")

# ==================================================
# COPY CELL FORMATTING
# ==================================================

def copy_format(source, target):

    target.font = copy(source.font)
    target.fill = copy(source.fill)
    target.border = copy(source.border)
    target.alignment = copy(source.alignment)
    target.number_format = source.number_format
    target.protection = copy(source.protection)


# ==================================================
# VALIDATE STRUCTURE
# ==================================================

def check_structure(source_ws, target_ws):

    # Check column headers.

    for col in range(1, last_column + 1):

        source_header = source_ws.cell(header_row, col).value
        target_header = target_ws.cell(header_row, col).value

        if source_header != target_header:

            raise ValueError(
                f"{target_ws.title}: Header mismatch "
                f"in column {col}: "
                f"{source_header} vs {target_header}"
            )

    # Report row counts without requiring them to match.

    print(f"  Template rows: {source_ws.max_row}")
    print(f"  Target rows:   {target_ws.max_row}")

    # Verify that the template has enough rows.

    if source_ws.max_row < target_ws.max_row:

        raise ValueError(
            f"{target_ws.title}: Template has insufficient rows."
        )

    # Verify that trading dates match within the target range.

    for row in range(first_data_row, target_ws.max_row + 1):

        source_date = source_ws.cell(row, 1).value
        target_date = target_ws.cell(row, 1).value

        if source_date != target_date:

            raise ValueError(
                f"{target_ws.title}: Date mismatch "
                f"at row {row}: "
                f"{source_date} vs {target_date}"
            )

    print("  Header and trading date checks passed.")

# ==================================================
# VALIDATE ALL SYMBOLS BEFORE MAKING CHANGES
# ==================================================

print("\nChecking headers and dates...")

for symbol in symbols:

    if symbol not in target_wb.sheetnames:

        raise ValueError(f"Missing symbol tab: {symbol}")

    check_structure(template_ws, target_wb[symbol])

    print(f"{symbol}: Structure check passed.")

print("All header and date checks passed.")

# ==================================================
# PROCESS EACH SYMBOL TAB
# ==================================================

total_formula_count = 0

for symbol in symbols:

    print(f"\nProcessing {symbol}...")

    ws = target_wb[symbol]

    # --------------------------------------------------
    # Copy column widths and visibility.
    # --------------------------------------------------

    for key, dim in template_ws.column_dimensions.items():

        ws.column_dimensions[key].width = dim.width
        ws.column_dimensions[key].hidden = dim.hidden

    # --------------------------------------------------
    # Copy formatting and formulas.
    # --------------------------------------------------

    formula_count = 0

    for row in range(1, ws.max_row + 1):

        ws.row_dimensions[row].height = (
            template_ws.row_dimensions[row].height
        )

        for col in range(1, last_column + 1):

            source = template_ws.cell(row, col)
            target = ws.cell(row, col)

            # Copy formatting for all columns.

            copy_format(source, target)

            # Preserve existing headers and raw inputs A:L.

            if row < first_data_row or col <= 12:
                continue

            # Preserve existing comments in AL.

            if col == 38:
                continue

            # Keep Final Validation FALSE in AK.

            if col == 37:

                target.value = False
                continue

            # Copy formulas, not hardcoded template values.

            if source.data_type == "f":

                formula = Translator(
                    source.value,
                    origin=source.coordinate
                ).translate_formula(target.coordinate)

                # Reject explicit references to corporate tabs.

                for corporate_ws in template_tabs:

                    if (
                        corporate_ws.title + "!" in formula
                        or "'" + corporate_ws.title + "'!" in formula
                    ):

                        raise ValueError(
                            f"{symbol}: Template-specific reference "
                            f"in {target.coordinate}: {formula}"
                        )

                target.value = formula

                formula_count += 1

        if row % 500 == 0:

            print(f"  Processed row {row:,}")

    # Remove freeze panes.

    ws.freeze_panes = None

    total_formula_count += formula_count

    print(f"{symbol}: {formula_count:,} formulas copied.")

# ==================================================
# FORMAT ADMINISTRATIVE TABS
# ==================================================

print("\nFormatting administrative tabs...")

for ws in target_wb.worksheets:

    # Remove freeze panes on every tab.

    ws.freeze_panes = None

    if ws.title in symbols:
        continue

    if ws.title not in template_wb.sheetnames:
        continue

    source_ws = template_wb[ws.title]

    print(f"Formatting {ws.title}...")

    # Copy column widths.

    for key, dim in source_ws.column_dimensions.items():

        ws.column_dimensions[key].width = dim.width

    # Copy row heights.

    for row_number, dim in source_ws.row_dimensions.items():

        ws.row_dimensions[row_number].height = dim.height

    # Copy formatting without replacing contents.

    for row in ws.iter_rows():

        for target in row:

            source = source_ws.cell(
                target.row,
                target.column
            )

            if source.has_style:

                copy_format(source, target)

# ==================================================
# VALIDATIONS TAB FORMATTING
# ==================================================

if "Validations" in target_wb.sheetnames:

    ws = target_wb["Validations"]

    # Center cells B28 and C28.

    for address in ["B28", "C28"]:

        alignment = copy(ws[address].alignment)
        alignment.horizontal = "center"

        ws[address].alignment = alignment

# ==================================================
# FORCE EXCEL RECALCULATION
# ==================================================

target_wb.calculation = CalcProperties(
    calcMode="auto",
    fullCalcOnLoad=True,
    forceFullCalc=True
)

# ==================================================
# SAVE OUTPUT
# ==================================================

print("\nSaving output workbook...")

target_wb.save(output_file)

template_wb.close()
target_wb.close()

# ==================================================
# COMPLETION SUMMARY
# ==================================================

print("\n" + "=" * 60)
print("PROCESS COMPLETE")
print("=" * 60)

print(f"Instruments processed: {len(symbols)}")
print(f"Total formulas copied: {total_formula_count:,}")
print(f"Output file: {output_file}")
print("Original workbooks remain unchanged.")
