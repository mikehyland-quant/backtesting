# %%
from pathlib import Path
from copy import copy
from datetime import datetime

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.properties import CalcProperties


# ============================================================
# 1. INPUT AND OUTPUT FILES
# ============================================================

folder = Path(__file__).resolve().parent

input_file = folder / "Aggregate_ETF_Data_V2.xlsx"
output_file = folder / "Aggregate_ETF_Data_V2_Updated.xlsx"

symbols = [
    "AGG", "BBAG", "BKAG", "BND",
    "IUSB", "SCHZ", "SPAB"
]

start_date = datetime(2017, 1, 3)
end_date = datetime(2026, 11, 30)

if not input_file.exists():
    raise FileNotFoundError(input_file)

if output_file.exists():
    raise FileExistsError(
        f"Output file already exists: {output_file}"
    )

print("Opening workbook...")
wb = load_workbook(input_file)


# ============================================================
# 2. FORMATTING
# ============================================================

research_fill = PatternFill(
    fill_type="solid", fgColor="C65911"
)

summary_fill = PatternFill(
    fill_type="solid", fgColor="008080"
)

yellow_fill = PatternFill(
    fill_type="solid", fgColor="FFF2CC"
)

orange_fill = PatternFill(
    fill_type="solid", fgColor="FCE4D6"
)

gray_fill = PatternFill(
    fill_type="solid", fgColor="E7E6E6"
)

white_font = Font(
    name="Calibri", bold=True, color="FFFFFF"
)

research_headers = {
    "U": "Research Close",
    "V": "Research Dividend",
    "W": "Price Source",
    "X": "Dividend Source",
    "Y": "Research Data Note"
}

fallback_counts = {}


# ============================================================
# 3. PROCESS EACH ETF
# ============================================================

for symbol in symbols:

    print(f"Processing {symbol}...")

    ws = wb[symbol]

    if ws["V1"].value != "Validation Metric":
        raise ValueError(
            f"Unexpected worksheet layout: {symbol}"
        )

    # Identify actual historical data rows.
    data_rows = [
        r for r in range(2, ws.max_row + 1)
        if isinstance(ws.cell(r, 1).value, datetime)
        and start_date <= ws.cell(r, 1).value <= end_date
    ]

    first_row = min(data_rows)
    last_row = max(data_rows)

    fallback_count = 0

    # --------------------------------------------------------
    # 3A. Move validation summary from V:W to AA:AB
    # --------------------------------------------------------

    for r in range(1, ws.max_row + 1):

        for old_col, new_col in [(22, 27), (23, 28)]:

            old_cell = ws.cell(r, old_col)
            new_cell = ws.cell(r, new_col)

            new_cell.value = copy(old_cell.value)
            new_cell._style = copy(old_cell._style)

            if old_cell.comment:
                new_cell.comment = copy(old_cell.comment)

            # Replace array formulas below with ordinary
            # formulas, avoiding old array-range references.
            if new_cell.data_type == "f":
                if not isinstance(new_cell.value, str):
                    new_cell.value = None

            old_cell.value = None
            old_cell.comment = None

    ws.column_dimensions["AA"].width = 45
    ws.column_dimensions["AB"].width = 19

    # --------------------------------------------------------
    # 3B. Create Research Data headers
    # --------------------------------------------------------

    for column, header in research_headers.items():

        cell = ws[f"{column}1"]
        cell.value = header
        cell.fill = research_fill
        cell.font = white_font
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True
        )

    ws.column_dimensions["U"].width = 19
    ws.column_dimensions["V"].width = 21
    ws.column_dimensions["W"].width = 16
    ws.column_dimensions["X"].width = 18
    ws.column_dimensions["Y"].width = 65
    ws.column_dimensions["Z"].width = 3

    # --------------------------------------------------------
    # 3C. Process individual observations
    # --------------------------------------------------------

    for r in data_rows:

        previous = r - 1

        ibkr_price = ws[f"B{r}"].value
        yahoo_price = ws[f"C{r}"].value

        has_ibkr = isinstance(ibkr_price, (int, float))
        has_yahoo = isinstance(yahoo_price, (int, float))

        # Research Close:
        # Prefer IBKR; otherwise use Yahoo.
        ws[f"U{r}"] = (
            f'=IF(ISNUMBER(B{r}),B{r},'
            f'IF(ISNUMBER(C{r}),C{r},""))'
        )

        # Research Dividend:
        # Use reported Yahoo cash dividends.
        # Preserve the distinction between zero and missing.
        ws[f"V{r}"] = (
            f'=IF(ISNUMBER(E{r}),E{r},"")'
        )

        # Price Source
        ws[f"W{r}"] = (
            f'=IF(ISNUMBER(B{r}),"IBKR",'
            f'IF(ISNUMBER(C{r}),"Yahoo",""))'
        )

        # Dividend Source
        ws[f"X{r}"] = (
            f'=IF(ISNUMBER(E{r}),"Yahoo","")'
        )

        # Price Validation:
        # Preserve existing price tolerances.
        # Reclassify single-source observations.
        ws[f"N{r}"] = (
            f'=IF(COUNT(B{r}:C{r})=0,"No Data",'
            f'IF(COUNT(B{r}:C{r})=1,"Single Source",'
            f'IF(ABS(L{r})<=0.0001,"Match",'
            f'IF(ABS(L{r})<=0.01,'
            f'"Minor Difference","Investigate"))))'
        )

        # Implied Dividend:
        # First observation cannot be tested.
        if r == first_row:

            ws[f"O{r}"] = '=""'

        else:

            ws[f"O{r}"] = (
                f'=IFERROR(IF(AND('
                f'ISNUMBER(C{previous}),'
                f'ISNUMBER(D{previous}),'
                f'ISNUMBER(C{r}),'
                f'ISNUMBER(D{r})),'
                f'C{previous}-C{r}*'
                f'D{previous}/D{r},""),"")'
            )

        # Overall Data Quality Status:
        # Material discrepancies and split reviews
        # take precedence over single-source status.
        ws[f"S{r}"] = (
            f'=IF(N{r}="No Data","No Data",'
            f'IF(OR(N{r}="Investigate",'
            f'Q{r}="Investigate",'
            f'R{r}="Review Split"),"Investigate",'
            f'IF(N{r}="Single Source","Single Source",'
            f'IF(OR(N{r}="Minor Difference",'
            f'Q{r}="Minor Difference",'
            f'Q{r}="Not Tested",'
            f'R{r}="No Data"),"Provisional","Pass"))))'
        )

        # ----------------------------------------------------
        # Research Data Notes
        # ----------------------------------------------------

        note = None

        if not has_ibkr and has_yahoo:

            fallback_count += 1

            if symbol in ["BND", "IUSB"]:
                note = (
                    "Yahoo fallback - IBKR history "
                    "unavailable before exchange transfer."
                )

            elif symbol == "SPAB":
                note = (
                    "Yahoo fallback - IBKR price unavailable; "
                    "possibly related to ticker change/split."
                )

            elif symbol == "BBAG":
                note = (
                    "Yahoo fallback - IBKR price unavailable; "
                    "reason unknown."
                )

            else:
                note = (
                    "Yahoo fallback - IBKR price unavailable."
                )

        elif has_ibkr and not has_yahoo:

            note = (
                "IBKR only - Yahoo price unavailable."
            )

        ws[f"Y{r}"] = note

        # Research data formatting
        ws[f"U{r}"].number_format = "0.0000"
        ws[f"V{r}"].number_format = "0.000000"

        for column in ["W", "X"]:
            ws[f"{column}{r}"].alignment = Alignment(
                horizontal="center"
            )

        if not has_ibkr and not has_yahoo:

            for column in ["U", "V", "W", "X", "Y"]:
                ws[f"{column}{r}"].fill = gray_fill

        elif has_ibkr != has_yahoo:

            for column in ["U", "W", "Y"]:
                ws[f"{column}{r}"].fill = yellow_fill

    fallback_counts[symbol] = fallback_count

    # --------------------------------------------------------
    # 3D. Update Validation Summary
    # --------------------------------------------------------

    n = last_row

    summary_metrics = [
        (
            "IBKR Price Observations",
            f"=COUNT(B2:B{n})"
        ),
        (
            "Yahoo Price Observations",
            f"=COUNT(C2:C{n})"
        ),
        (
            "Price Matches",
            f'=COUNTIF(N2:N{n},"Match")'
        ),
        (
            "Minor Price Differences",
            f'=COUNTIF(N2:N{n},"Minor Difference")'
        ),
        (
            "Material Price Differences",
            f'=COUNTIF(N2:N{n},"Investigate")'
        ),
        (
            "Single Source Prices",
            f'=COUNTIF(N2:N{n},"Single Source")'
        ),
        (
            "Average Absolute Price Difference",
            f'=IFERROR((SUMIF(L2:L{n},">0")'
            f'-SUMIF(L2:L{n},"<0"))/COUNT(L2:L{n}),"")'
        ),
        (
            "Maximum Absolute Price Difference",
            f"=MAX(MAX(L2:L{n}),-MIN(L2:L{n}))"
        ),
        ("", None),
        (
            "Reported Dividend Events",
            f'=COUNTIF(E2:E{n},">0")'
        ),
        (
            "Total Reported Dividends",
            f"=SUM(E2:E{n})"
        ),
        (
            "Total Implied Dividends",
            f"=SUM(O2:O{n})"
        ),
        (
            "Net Dividend Difference",
            f"=SUM(P2:P{n})"
        ),
        (
            "Dividend Matches",
            f'=COUNTIF(Q2:Q{n},"Match")'
        ),
        (
            "Minor Dividend Differences",
            f'=COUNTIF(Q2:Q{n},"Minor Difference")'
        ),
        (
            "Material Dividend Differences",
            f'=COUNTIF(Q2:Q{n},"Investigate")'
        ),
        (
            "Split Events",
            f'=COUNTIF(R2:R{n},"Review Split")'
        ),
        (
            "Overall Pass",
            f'=COUNTIF(S2:S{n},"Pass")'
        ),
        (
            "Overall Provisional",
            f'=COUNTIF(S2:S{n},"Provisional")'
        ),
        (
            "Overall Single Source",
            f'=COUNTIF(S2:S{n},"Single Source")'
        ),
        (
            "Overall Investigate",
            f'=COUNTIF(S2:S{n},"Investigate")'
        ),
        ("", None),
        (
            "Average Signed Price Difference",
            f"=AVERAGE(L2:L{n})"
        ),
        (
            "Maximum Positive Price Difference",
            f"=MAX(L2:L{n})"
        ),
        (
            "Maximum Negative Price Difference",
            f"=MIN(L2:L{n})"
        ),
        (
            "Average Absolute Price Difference (bps)",
            f'=IFERROR((SUMIF(M2:M{n},">0")'
            f'-SUMIF(M2:M{n},"<0"))/COUNT(M2:M{n}),"")'
        ),
        (
            "Maximum Absolute Price Difference (bps)",
            f"=MAX(MAX(M2:M{n}),-MIN(M2:M{n}))"
        ),
        (
            "Price Differences Greater Than 2 Cents",
            f'=COUNTIF(L2:L{n},">0.020001")'
            f'+COUNTIF(L2:L{n},"<-0.020001")'
        ),
        (
            "Price Differences Greater Than 5 Cents",
            f'=COUNTIF(L2:L{n},">0.050001")'
            f'+COUNTIF(L2:L{n},"<-0.050001")'
        ),
        (
            "Price Differences Greater Than 10 Cents",
            f'=COUNTIF(L2:L{n},">0.100001")'
            f'+COUNTIF(L2:L{n},"<-0.100001")'
        ),
        ("", None),
        (
            "Research Price Observations",
            f"=COUNT(U2:U{n})"
        ),
        (
            "Research Prices - IBKR",
            f'=COUNTIF(W2:W{n},"IBKR")'
        ),
        (
            "Research Prices - Yahoo",
            f'=COUNTIF(W2:W{n},"Yahoo")'
        ),
        (
            "Research Dividend Events",
            f'=COUNTIF(V2:V{n},">0")'
        ),
        (
            "Total Research Dividends",
            f"=SUM(V2:V{n})"
        ),
        (
            "Research Prices Missing Within History",
            f'=COUNTBLANK(U{next(r for r in data_rows if isinstance(ws[f"B{r}"].value, (int, float)) or isinstance(ws[f"C{r}"].value, (int, float)))}:U{n})'
        )
    ]

    ws["AA1"] = "Validation Metric"
    ws["AB1"] = "Result"

    for column in ["AA", "AB"]:
        ws[f"{column}1"].fill = summary_fill
        ws[f"{column}1"].font = white_font

    for r, (label, formula) in enumerate(
        summary_metrics, start=2
    ):

        ws[f"AA{r}"] = label
        ws[f"AB{r}"] = formula

        if "(bps)" in label:

            ws[f"AB{r}"].number_format = "0.00"

        elif (
            "Difference" in label
            and "Differences" not in label
        ) or "Total" in label:

            ws[f"AB{r}"].number_format = (
                "#,##0.000000;(#,##0.000000);-"
            )

        else:

            ws[f"AB{r}"].number_format = (
                "#,##0;(#,##0);-"
            )

    # --------------------------------------------------------
    # 3E. Conditional formatting and worksheet layout
    # --------------------------------------------------------

    ws.conditional_formatting.add(
        f"N2:N{n}",
        FormulaRule(
            formula=['N2="Single Source"'],
            fill=yellow_fill
        )
    )

    ws.conditional_formatting.add(
        f"S2:S{n}",
        FormulaRule(
            formula=['S2="Single Source"'],
            fill=yellow_fill
        )
    )

    ws.conditional_formatting.add(
        f"U2:U{n}",
        FormulaRule(
            formula=['$W2="Yahoo"'],
            fill=yellow_fill
        )
    )

    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:Y{n}"

    print(
        f"  {symbol}: "
        f"{fallback_count:,} Yahoo fallback prices"
    )


# ============================================================
# 4. RECALCULATE WHEN OPENED IN EXCEL
# ============================================================

wb.calculation = CalcProperties(
    calcMode="auto",
    fullCalcOnLoad=True,
    forceFullCalc=True
)


# ============================================================
# 5. SAVE AND VERIFY
# ============================================================

print("\nSaving updated workbook...")

wb.save(output_file)
wb.close()

check_wb = load_workbook(
    output_file,
    read_only=True,
    data_only=False
)

for symbol in symbols:

    ws = check_wb[symbol]

    assert ws["U1"].value == "Research Close"
    assert ws["V1"].value == "Research Dividend"
    assert ws["W1"].value == "Price Source"
    assert ws["AA1"].value == "Validation Metric"

check_wb.close()

print("\n" + "=" * 60)
print("YAHOO FALLBACK PRICE SUMMARY")
print("=" * 60)

for symbol, count in fallback_counts.items():
    print(f"{symbol:6s} {count:8,}")

print("-" * 60)
print(f"{'TOTAL':6s} {sum(fallback_counts.values()):8,}")

print("\nWorkbook successfully saved:")
print(output_file)


