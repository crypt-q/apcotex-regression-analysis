"""Build analysis/Apcotex_Data.xlsx — the input data for the regression notebook.

Figures: standalone audited financial statements of Apcotex Industries Ltd,
FY2016-17 to FY2025-26, in ₹ crore (EPS in ₹), compiled from Screener.in.

Usage:  python scripts/make_data.py
"""
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "analysis" / "Apcotex_Data.xlsx"

YEARS = ["FY17", "FY18", "FY19", "FY20", "FY21", "FY22", "FY23", "FY24", "FY25", "FY26"]
FY_END = [f"31-Mar-{y}" for y in range(2017, 2027)]

INCOME = {
    "Sales":        [388, 526, 626, 496, 541, 957, 1080, 1125, 1392, 1442],
    "Expenses":     [358, 461, 556, 461, 471, 817, 921, 1011, 1268, 1264],
    "EBITDA":       [30, 66, 69, 34, 70, 140, 159, 114, 125, 177],
    "Other_Income": [29, 5, 8, 6, 5, 8, 7, 8, 10, 18],
    "Interest":     [4, 3, 4, 2, 4, 3, 5, 16, 17, 11],
    "Depreciation": [12, 12, 12, 13, 15, 14, 15, 32, 42, 50],
    "PBT":          [43, 56, 62, 25, 57, 130, 146, 75, 76, 135],
    "Net_Profit":   [35, 39, 47, 17, 44, 99, 108, 54, 54, 101],
    "EPS":          [6.75, 7.46, 9.00, 3.21, 8.52, 19.06, 20.82, 10.39, 10.43, 19.56],
}
BALANCE = {
    "Equity_Capital":    [10] * 10,
    "Reserves":          [213, 236, 267, 241, 295, 386, 466, 511, 543, 611],
    "Net_Worth":         None,  # Excel formula: Equity_Capital + Reserves
    "Borrowings":        [22, 17, 4, 49, 15, 50, 152, 188, 189, 96],
    "Other_Liabilities": [52, 80, 95, 97, 132, 158, 176, 212, 256, 269],
    "Total_Liabilities": [297, 344, 377, 397, 452, 605, 803, 922, 999, 986],
    "Fixed_Assets":      [88, 79, 76, 125, 145, 157, 385, 386, 386, 364],
    "CWIP":              [6, 9, 21, 19, 12, 39, 12, 8, 12, 11],
    "Investments":       [40, 75, 69, 54, 82, 98, 88, 111, 106, 117],
    "Other_Assets":      [163, 181, 210, 198, 213, 312, 318, 417, 495, 494],
    "Total_Assets":      [297, 344, 377, 397, 452, 605, 803, 922, 999, 986],
}
CASH = {
    "CFO":           [22, 53, 39, 36, 75, 48, 121, 40, 85, 203],
    "CFI":           [-8, -10, -8, -42, -37, -67, -179, -20, -29, -57],
    "CFF":           [-17, -18, -30, 7, -46, 12, 71, -13, -44, -141],
    "Net_Cash_Flow": [-3, 25, 1, 1, -8, -8, 13, 8, 11, 5],
}

F = "Arial"
HDR_FILL = PatternFill("solid", fgColor="1F3864")
thin = Side(style="thin", color="BFBFBF")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
BLUE = Font(name=F, size=10, color="0000FF")      # reported input
BLACK = Font(name=F, size=10, color="000000")     # formula
HDR = Font(name=F, size=10, bold=True, color="FFFFFF")
NOTE = Font(name=F, size=9, italic=True)


def write_sheet(ws, title, cols):
    ws.title = title
    headers = ["Year", "t", "FY_End"] + list(cols)
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font, cell.fill, cell.border = HDR, HDR_FILL, BOX
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    for i in range(10):
        r = i + 2
        for c, v in enumerate([YEARS[i], i + 1, FY_END[i]], 1):
            ws.cell(row=r, column=c, value=v).font = BLUE
        for c, (name, values) in enumerate(cols.items(), 4):
            cell = ws.cell(row=r, column=c)
            if values is None:
                cell.value, cell.font = f"=D{r}+E{r}", BLACK
            else:
                cell.value, cell.font = values[i], BLUE
            cell.number_format = "0.00" if name == "EPS" else '#,##0;(#,##0);"-"'
        for c in range(1, len(headers) + 1):
            ws.cell(row=r, column=c).border = BOX
            ws.cell(row=r, column=c).alignment = Alignment(horizontal="center")
    for c in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(c)].width = 14
    ws.freeze_panes = "B2"
    ws.cell(row=13, column=1, value="All amounts in ₹ crore (EPS in ₹). Standalone figures. "
            "Blue = reported input; black = formula.").font = NOTE
    ws.cell(row=14, column=1, value="Source: Apcotex Industries Ltd annual reports FY2016-17 to FY2025-26, "
            "compiled from https://www.screener.in/company/APCOTEXIND/ (accessed 23-Oct-2026).").font = NOTE


def main():
    wb = Workbook()
    write_sheet(wb.active, "Income_Statement", INCOME)
    write_sheet(wb.create_sheet(), "Balance_Sheet", BALANCE)
    write_sheet(wb.create_sheet(), "Cash_Flow", CASH)

    ws = wb.create_sheet("Notes")
    notes = [
        ("Apcotex Industries Ltd – Input data for regression analysis", True), ("", False),
        ("Sheets", True),
        ("Income_Statement – revenue, expenses, profit and EPS (FY17–FY26)", False),
        ("Balance_Sheet – equity, reserves, net worth, borrowings and assets as at 31 March", False),
        ("Cash_Flow – cash flow from operating, investing and financing activities", False), ("", False),
        ("Conventions", True),
        ("t = time variable (1 = FY17 … 10 = FY26), the independent variable in the trend regressions", False),
        ("All amounts in ₹ crore except EPS (₹), rounded to the nearest crore as published.", False),
        ("Blue font = reported input value; black font = formula (Net_Worth = Equity_Capital + Reserves).", False),
        ("Column headers are used directly by the Python notebook – do not rename them.", False), ("", False),
        ("Source", True),
        ("Standalone audited financial statements of Apcotex Industries Ltd, compiled from Screener.in "
         "(https://www.screener.in/company/APCOTEXIND/), accessed 23 October 2026.", False),
    ]
    for i, (text, bold) in enumerate(notes, 1):
        ws.cell(row=i, column=1, value=text).font = Font(name=F, size=11 if bold else 10, bold=bold)
    ws.column_dimensions["A"].width = 120
    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT)
    print(f"Saved {OUT.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
