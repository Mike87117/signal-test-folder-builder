"""產生測試清單 XLSX。"""

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation


def build_workbook(rows):
    """rows 為 core.matrix_rows() 的結果。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "Test Matrix"

    headers = [
        "Mainboard Vendor",
        "Card",
        "Card Vendor",
        "Cable",
        "Connector",
        "Slot",
        "GEN",
        "Test Item",
        "Result",
        "Tester",
        "Date",
        "Note",
    ]
    ws.append(headers)
    for row in rows:
        ws.append(list(row) + [""] * (len(headers) - len(row)))

    for cell in ws[1]:
        cell.font = Font(bold=True)

    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{ws.max_row}"
    ws.freeze_panes = "A2"

    for col_idx in range(1, len(headers) + 1):
        col_letter = get_column_letter(col_idx)
        max_len = len(headers[col_idx - 1])
        for cell in ws[col_letter]:
            if cell.value is None:
                continue
            max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = min(max_len + 2, 80)

    result_col = get_column_letter(headers.index("Result") + 1)
    dv = DataValidation(type="list", formula1='"PASS,FAIL,NA,BLOCK"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"{result_col}2:{result_col}{ws.max_row}")

    pass_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    fail_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    ws.conditional_formatting.add(
        f"{result_col}2:{result_col}{ws.max_row}",
        FormulaRule(formula=[f'${result_col}2="PASS"'], fill=pass_fill),
    )
    ws.conditional_formatting.add(
        f"{result_col}2:{result_col}{ws.max_row}",
        FormulaRule(formula=[f'${result_col}2="FAIL"'], fill=fail_fill),
    )

    summary = wb.create_sheet("Summary")
    summary["A1"] = "Total Cases"
    summary["B1"] = ws.max_row - 1
    for row_idx, result in enumerate(["PASS", "FAIL", "NA", "BLOCK"], start=2):
        summary[f"A{row_idx}"] = f"{result} Count"
        summary[f"B{row_idx}"] = f"=COUNTIF('Test Matrix'!{result_col}:{result_col},\"{result}\")"
    summary["A6"] = "Untested Count"
    summary["B6"] = "=B1-SUM(B2:B5)"
    summary["A7"] = "PASS Rate"
    summary["B7"] = "=IF(B1=0,0,B2/B1)"
    summary["B7"].number_format = "0.00%"
    for row_idx in range(1, 8):
        summary[f"A{row_idx}"].font = Font(bold=True)
    summary.column_dimensions["A"].width = 18
    summary.column_dimensions["B"].width = 18
    return wb
