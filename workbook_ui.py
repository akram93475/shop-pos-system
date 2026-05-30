from __future__ import annotations

from pathlib import Path
from typing import Dict

from openpyxl import load_workbook
from openpyxl.workbook.protection import WorkbookProtection
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import PatternFill, Protection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.protection import SheetProtection
from openpyxl.utils import get_column_letter, quote_sheetname

from config import (
    DAILY_ENTRY_SHEET,
    SHEET_CUSTOMER_MASTER,
    SHEET_LISTS,
    SHEET_VENDOR_MASTER,
)


MAX_ENTRY_ROW = 1000


def clean_text(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def get_header_map(ws) -> Dict[str, int]:
    return {
        clean_text(ws.cell(1, col).value): col
        for col in range(1, ws.max_column + 1)
        if clean_text(ws.cell(1, col).value)
    }


def ensure_header(ws, header: str) -> int:
    headers = get_header_map(ws)
    if header in headers:
        return headers[header]
    col = ws.max_column + 1
    ws.cell(1, col).value = header
    return col


def list_range(wb, header: str) -> str:
    ws = wb[SHEET_LISTS]
    headers = get_header_map(ws)
    col = headers[header]
    last_row = 1
    for row in range(ws.max_row, 1, -1):
        if clean_text(ws.cell(row, col).value):
            last_row = row
            break
    letter = get_column_letter(col)
    return f"={quote_sheetname(SHEET_LISTS)}!${letter}$2:${letter}${last_row}"


def clear_daily_validations(ws) -> None:
    ws.data_validations.dataValidation = []


def add_list_validation(wb, ws, header: str, source_header: str, allow_blank: bool) -> None:
    headers = get_header_map(ws)
    col = headers[header]
    letter = get_column_letter(col)
    dv = DataValidation(
        type="list",
        formula1=list_range(wb, source_header),
        allow_blank=allow_blank,
    )
    dv.errorTitle = "Invalid Entry"
    dv.error = "Please choose a value from the dropdown list."
    dv.promptTitle = header
    dv.prompt = "Choose from the dropdown."
    ws.add_data_validation(dv)
    dv.add(f"{letter}2:{letter}{MAX_ENTRY_ROW}")


def add_daily_validations(wb, ws) -> None:
    headers = get_header_map(ws)

    add_list_validation(wb, ws, "Type", "Type", False)
    add_list_validation(wb, ws, "Action", "Action", False)
    add_list_validation(wb, ws, "Cycle", "Cycle Days", True)
    add_list_validation(wb, ws, "Payment Method", "Payment Method", True)

    amount_col = get_column_letter(headers["Amount"])
    amount_dv = DataValidation(
        type="decimal",
        operator="greaterThan",
        formula1="0",
        allow_blank=False,
    )
    amount_dv.errorTitle = "Invalid Amount"
    amount_dv.error = "Amount must be greater than zero."
    ws.add_data_validation(amount_dv)
    amount_dv.add(f"{amount_col}2:{amount_col}{MAX_ENTRY_ROW}")

    date_col = get_column_letter(headers["Date"])
    date_dv = DataValidation(
        type="date",
        operator="greaterThanOrEqual",
        formula1="DATE(2020,1,1)",
        allow_blank=False,
    )
    date_dv.errorTitle = "Invalid Date"
    date_dv.error = "Enter a valid date."
    ws.add_data_validation(date_dv)
    date_dv.add(f"{date_col}2:{date_col}{MAX_ENTRY_ROW}")

    bill_id_col = get_column_letter(headers["Bill ID"])
    action_col = get_column_letter(headers["Action"])
    bill_id_dv = DataValidation(
        type="custom",
        formula1=f'=OR(${action_col}2="Paid",${action_col}2="",LEN(TRIM(${bill_id_col}2&""))>0)',
        allow_blank=True,
    )
    bill_id_dv.errorTitle = "Bill ID Required"
    bill_id_dv.error = "Bill ID is required for New Bill and Return. It is optional for Paid."
    bill_id_dv.promptTitle = "Bill ID"
    bill_id_dv.prompt = "Enter invoice/POS Bill ID for New Bill and Return. Leave blank for vendor-level proportional Paid entries."
    ws.add_data_validation(bill_id_dv)
    bill_id_dv.add(f"{bill_id_col}2:{bill_id_col}{MAX_ENTRY_ROW}")


def add_daily_autofill_formulas(ws) -> None:
    headers = get_header_map(ws)
    party_type = get_column_letter(headers["Type"])
    party_id = get_column_letter(headers["Party ID"])
    party_name = get_column_letter(headers["Party Name"])
    phone = get_column_letter(headers["Phone"])

    vendor_name_lookup = (
        f'IFERROR(INDEX({quote_sheetname(SHEET_VENDOR_MASTER)}!$B:$B,'
        f'MATCH(${party_id}ROWNUM,{quote_sheetname(SHEET_VENDOR_MASTER)}!$A:$A,0)),'
        '"ID NOT FOUND - ADD TO MASTER")'
    )
    customer_name_lookup = (
        f'IFERROR(INDEX({quote_sheetname(SHEET_CUSTOMER_MASTER)}!$B:$B,'
        f'MATCH(${party_id}ROWNUM,{quote_sheetname(SHEET_CUSTOMER_MASTER)}!$A:$A,0)),'
        '"ID NOT FOUND - ADD TO MASTER")'
    )
    vendor_phone_lookup = (
        f'IFERROR(INDEX({quote_sheetname(SHEET_VENDOR_MASTER)}!$C:$C,'
        f'MATCH(${party_id}ROWNUM,{quote_sheetname(SHEET_VENDOR_MASTER)}!$A:$A,0)),'
        '"ID NOT FOUND - ADD TO MASTER")'
    )
    customer_phone_lookup = (
        f'IFERROR(INDEX({quote_sheetname(SHEET_CUSTOMER_MASTER)}!$C:$C,'
        f'MATCH(${party_id}ROWNUM,{quote_sheetname(SHEET_CUSTOMER_MASTER)}!$A:$A,0)),'
        '"ID NOT FOUND - ADD TO MASTER")'
    )

    for row in range(2, MAX_ENTRY_ROW + 1):
        name_formula = (
            f'=IF(${party_id}{row}="","",'
            f'IF(OR(${party_type}{row}="Vendor",LEFT(UPPER(${party_id}{row}),1)="V"),{vendor_name_lookup.replace("ROWNUM", str(row))},'
            f'IF(OR(${party_type}{row}="Customer",LEFT(UPPER(${party_id}{row}),1)="C"),{customer_name_lookup.replace("ROWNUM", str(row))},'
            '"UNKNOWN PARTY TYPE")))'
        )
        phone_formula = (
            f'=IF(${party_id}{row}="","",'
            f'IF(OR(${party_type}{row}="Vendor",LEFT(UPPER(${party_id}{row}),1)="V"),{vendor_phone_lookup.replace("ROWNUM", str(row))},'
            f'IF(OR(${party_type}{row}="Customer",LEFT(UPPER(${party_id}{row}),1)="C"),{customer_phone_lookup.replace("ROWNUM", str(row))},'
            '"UNKNOWN PARTY TYPE")))'
        )
        ws[f"{party_name}{row}"].value = name_formula
        ws[f"{phone}{row}"].value = phone_formula


def add_daily_warning_format(ws) -> None:
    ws.conditional_formatting._cf_rules.clear()
    headers = get_header_map(ws)
    bad_fill = PatternFill("solid", fgColor="FCE4D6")
    good_fill = PatternFill("solid", fgColor="E2F0D9")

    processed_col = get_column_letter(headers["Processed"])
    last_col = get_column_letter(ws.max_column)
    ws.conditional_formatting.add(
        f"A2:{last_col}{MAX_ENTRY_ROW}",
        FormulaRule(formula=[f'${processed_col}2="YES"'], fill=good_fill),
    )
    for header in ["Date", "Type", "Action", "Amount"]:
        col = get_column_letter(headers[header])
        ws.conditional_formatting.add(
            f"{col}2:{col}{MAX_ENTRY_ROW}",
            FormulaRule(formula=[f'LEN(TRIM({col}2&""))=0'], fill=bad_fill),
        )
    bill_id_col = get_column_letter(headers["Bill ID"])
    action_col = get_column_letter(headers["Action"])
    ws.conditional_formatting.add(
        f"{bill_id_col}2:{bill_id_col}{MAX_ENTRY_ROW}",
        FormulaRule(
            formula=[f'AND(OR(${action_col}2="New Bill",${action_col}2="Return"),LEN(TRIM({bill_id_col}2&""))=0)'],
            fill=bad_fill,
        ),
    )
    party_name_col = get_column_letter(headers["Party Name"])
    ws.conditional_formatting.add(
        f"{party_name_col}2:{party_name_col}{MAX_ENTRY_ROW}",
        FormulaRule(formula=[f'ISNUMBER(SEARCH("ID NOT FOUND",{party_name_col}2&""))'], fill=bad_fill),
    )


def remove_all_protection(wb) -> None:
    if wb.security is None:
        wb.security = WorkbookProtection()
    wb.security.lockStructure = False
    wb.security.lockWindows = False
    wb.security.lockRevision = False
    wb.security.workbookPassword = ""
    wb.security.revisionsPassword = ""
    for ws in wb.worksheets:
        ws.protection = SheetProtection(sheet=False, objects=False, scenarios=False)
        for row in ws.iter_rows(min_row=1, max_row=max(ws.max_row, 1), min_col=1, max_col=max(ws.max_column, 1)):
            for cell in row:
                cell.protection = Protection(locked=False, hidden=False)


def configure_calculation(wb) -> None:
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcOnSave = True


def format_daily_entry_inputs(ws) -> None:
    headers = get_header_map(ws)
    for header in ["Party ID", "Bill ID", "Phone"]:
        if header not in headers:
            continue
        letter = get_column_letter(headers[header])
        for row in range(2, MAX_ENTRY_ROW + 1):
            ws[f"{letter}{row}"].number_format = "@"


def apply_workbook_ui(wb) -> None:
    ws = wb[DAILY_ENTRY_SHEET]
    required_headers = [
        "Date",
        "Type",
        "Party ID",
        "Party Name",
        "Phone",
        "Bill ID",
        "Action",
        "Product",
        "Amount",
        "Cycle",
        "Payment Method",
        "Notes",
        "Processed",
    ]
    for header in required_headers:
        ensure_header(ws, header)

    clear_daily_validations(ws)
    add_daily_validations(wb, ws)
    add_daily_autofill_formulas(ws)
    add_daily_warning_format(ws)
    format_daily_entry_inputs(ws)
    configure_calculation(wb)
    remove_all_protection(wb)


def ensure_workbook_ui(file_name: str | Path) -> None:
    wb = load_workbook(file_name)
    apply_workbook_ui(wb)
    wb.save(file_name)
