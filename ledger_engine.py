# ledger_engine.py

from __future__ import annotations

import datetime as dt
from typing import Any, Dict, List, Optional

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter

from config import (
    FILE_NAME,
    SHEET_VENDOR_BILLS,
    SHEET_CUSTOMER_RECOVERY,
    SHEET_LEDGERS_VENDOR,
    SHEET_LEDGERS_CUSTOMER,
    SHEET_CASH_CONTROL,
    SHEET_DASHBOARD,
    SHEET_CONTROL,
    SHEET_LISTS,
    DAILY_ENTRY_SHEET,
    SHEET_VENDOR_PAYMENTS,
    SHEET_CUSTOMER_PAYMENTS,
    SHEET_VENDOR_MASTER,
    SHEET_CUSTOMER_MASTER,
)

# ==========================================
# HELPERS
# ==========================================

def clean_text(value: Any) -> str:
    if pd.isna(value):
        return ""
    text = str(value).strip()
    if text.endswith(".0"):
        text = text[:-2]
    return text


def to_number(value: Any, default: float = 0.0) -> float:
    try:
        if pd.isna(value):
            return default
        text = str(value).strip().replace(",", "")
        if text == "":
            return default
        return float(text)
    except Exception:
        return default


def to_date(value: Any) -> Optional[dt.date]:

    if pd.isna(value):
        return None

    text = str(value).strip()

    try:
        # Pakistani format
        if "-" in text and len(text.split("-")[0]) <= 2:
            parsed = pd.to_datetime(
                text,
                format="%d-%m-%Y",
                errors="coerce"
            )
        else:
            # ISO format
            parsed = pd.to_datetime(
                text,
                errors="coerce"
            )

        if pd.isna(parsed):
            return None

        return parsed.date()

    except Exception:
        return None


def date_to_str(value: Optional[dt.date]) -> str:
    if not value:
        return ""
    return value.strftime("%d-%m-%Y")


def safe_get(df: pd.DataFrame, column: str, default=None):
    if column in df.columns:
        return df[column]
    return default


def ensure_numeric(df: pd.DataFrame, cols: List[str]) -> pd.DataFrame:
    for col in cols:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
    return df


# ==========================================
# LOAD SOURCE DATA
# ==========================================

def load_vendor_bills(file_name: str = FILE_NAME) -> pd.DataFrame:
    df = pd.read_excel(file_name, sheet_name=SHEET_VENDOR_BILLS)
    df.columns = [clean_text(c) for c in df.columns]
    key_cols = [c for c in ["Bill ID", "Vendor ID", "Vendor Name"] if c in df.columns]
    if key_cols:
        df = df.dropna(how="all", subset=key_cols).copy()
    df = ensure_numeric(
        df,
        ["Bill Amount", "Paid Amount", "Remaining", "Daily Target", "Payment Cycle Days"],
    )
    return df


def load_customer_recovery(file_name: str = FILE_NAME) -> pd.DataFrame:
    df = pd.read_excel(file_name, sheet_name=SHEET_CUSTOMER_RECOVERY)
    df.columns = [clean_text(c) for c in df.columns]
    key_cols = [c for c in ["Bill ID", "Customer ID", "Customer Name"] if c in df.columns]
    if key_cols:
        df = df.dropna(how="all", subset=key_cols).copy()
    df = ensure_numeric(df, ["Bill Amount", "Paid", "Remaining", "Overdue Days"])
    return df


# ==========================================
# VENDOR LEDGER BUILD
# ==========================================

def build_vendor_ledger(vendor_df: pd.DataFrame) -> pd.DataFrame:
    """
    Builds a searchable vendor ledger from Vendor_Bills.
    One row = one vendor bill line.
    """
    if vendor_df.empty:
        return pd.DataFrame(
            columns=[
                "Date",
                "Vendor ID",
                "Vendor Name",
                "Phone",
                "Product",
                "Bill ID",
                "Payment Type",
                "Cycle Days",
                "Bill Amount",
                "Paid Amount",
                "Remaining",
                "Status",
                "Start Date",
                "Expected Clear Date",
                "Last Payment Date",
                "Notes",
            ]
        )

    ledger = pd.DataFrame()

    ledger["Date"] = safe_get(vendor_df, "Date", "")
    ledger["Vendor ID"] = safe_get(vendor_df, "Vendor ID", "")
    ledger["Vendor Name"] = safe_get(vendor_df, "Vendor Name", "")
    ledger["Phone"] = safe_get(vendor_df, "Phone", "")
    ledger["Product"] = safe_get(vendor_df, "Product Name", "")
    ledger["Bill ID"] = safe_get(vendor_df, "Bill ID", "")
    ledger["Payment Type"] = safe_get(vendor_df, "Payment Type", "")
    ledger["Cycle Days"] = safe_get(vendor_df, "Payment Cycle Days", 0)
    ledger["Bill Amount"] = safe_get(vendor_df, "Bill Amount", 0)
    ledger["Paid Amount"] = safe_get(vendor_df, "Paid Amount", 0)
    ledger["Remaining"] = safe_get(vendor_df, "Remaining", 0)
    ledger["Status"] = safe_get(vendor_df, "Bill Status", "")
    ledger["Start Date"] = safe_get(vendor_df, "Start Date", "")
    ledger["Expected Clear Date"] = safe_get(vendor_df, "Expected Clear Date", "")
    ledger["Last Payment Date"] = safe_get(vendor_df, "Last Payment Date", "")
    ledger["Notes"] = safe_get(vendor_df, "Notes", "")

    # Make sure dates are readable strings
    for col in ["Date", "Start Date", "Expected Clear Date", "Last Payment Date"]:
        if col in ledger.columns:
            ledger[col] = ledger[col].apply(lambda x: date_to_str(to_date(x)) if pd.notna(x) and str(x).strip() != "" else "")

    ledger = ledger.fillna("")
    return ledger


# ==========================================
# CUSTOMER LEDGER BUILD
# ==========================================

def build_customer_ledger(customer_df: pd.DataFrame) -> pd.DataFrame:
    """
    Builds a searchable customer ledger from Customer_Recovery.
    One row = one customer bill line.
    """
    if customer_df.empty:
        return pd.DataFrame(
            columns=[
                "Date",
                "Bill ID",
                "Customer ID",
                "Customer Name",
                "Phone",
                "Area",
                "Bill Amount",
                "Paid",
                "Remaining",
                "Due Date",
                "Overdue Days",
                "Status",
                "Notes",
            ]
        )

    ledger = pd.DataFrame()

    ledger["Date"] = safe_get(customer_df, "Date", "")
    ledger["Bill ID"] = safe_get(customer_df, "Bill ID", "")
    ledger["Customer ID"] = safe_get(customer_df, "Customer ID", "")
    ledger["Customer Name"] = safe_get(customer_df, "Customer Name", "")
    ledger["Phone"] = safe_get(customer_df, "Phone", "")
    ledger["Area"] = safe_get(customer_df, "Area", "")
    ledger["Bill Amount"] = safe_get(customer_df, "Bill Amount", 0)
    ledger["Paid"] = safe_get(customer_df, "Paid", 0)
    ledger["Remaining"] = safe_get(customer_df, "Remaining", 0)
    ledger["Due Date"] = safe_get(customer_df, "Due Date", "")
    ledger["Overdue Days"] = safe_get(customer_df, "Overdue Days", 0)
    ledger["Status"] = safe_get(customer_df, "Status", "")
    ledger["Notes"] = safe_get(customer_df, "Notes", "")

    for col in ["Date", "Due Date"]:
        if col in ledger.columns:
            ledger[col] = ledger[col].apply(lambda x: date_to_str(to_date(x)) if pd.notna(x) and str(x).strip() != "" else "")

    ledger = ledger.fillna("")
    return ledger


# ==========================================
# SAVE LEDGERS TO EXCEL
# ==========================================

def format_ledger_sheet(ws) -> None:
    header_fill = PatternFill("solid", fgColor="375623")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=11)
    thin = Side(style="thin", color="D9EAD3")
    medium = Side(style="medium", color="A9D18E")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_border = Border(left=thin, right=thin, top=medium, bottom=medium)

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{max(ws.max_row, 2)}"
    ws.row_dimensions[1].height = 26

    for row in ws.iter_rows():
        for cell in row:
            cell.font = body_font
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            cell.border = border
            cell.protection = Protection(locked=True)

    money_headers = {"Bill Amount", "Paid Amount", "Paid", "Remaining"}
    date_headers = {"Date", "Start Date", "Expected Clear Date", "Last Payment Date", "Due Date"}

    for col in range(1, ws.max_column + 1):
        header = clean_text(ws.cell(1, col).value)
        letter = get_column_letter(col)
        width = max(len(header) + 4, 12)

        cell = ws.cell(1, col)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = header_border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for row in range(2, min(ws.max_row, 80) + 1):
            value = ws.cell(row, col).value
            if value is not None:
                width = max(width, min(len(str(value)) + 3, 35))

        ws.column_dimensions[letter].width = min(max(width, 12), 35)

        if header in money_headers:
            for row in range(2, ws.max_row + 1):
                ws.cell(row, col).number_format = "#,##0.00"
        elif header in date_headers:
            for row in range(2, ws.max_row + 1):
                ws.cell(row, col).number_format = "dd-mm-yyyy"

    ws.protection.sheet = True
    ws.protection.password = "pos"
    ws.protection.selectLockedCells = True
    ws.protection.selectUnlockedCells = False


def save_dataframe_to_sheet(wb, sheet_name: str, df: pd.DataFrame) -> None:
    """
    Clears existing sheet and writes df from A1.
    If sheet doesn't exist, creates it.
    """
    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        wb.remove(ws)

    ws = wb.create_sheet(title=sheet_name)

    # Write headers
    for col_idx, col_name in enumerate(df.columns, start=1):
        ws.cell(row=1, column=col_idx).value = col_name

    # Write data
    for row_idx, (_, row) in enumerate(df.iterrows(), start=2):
        for col_idx, value in enumerate(row.tolist(), start=1):
            ws.cell(row=row_idx, column=col_idx).value = value

    format_ledger_sheet(ws)


def save_workbook(wb, file_name: str) -> None:
    try:
        from workbook_ui import apply_workbook_ui
        apply_workbook_ui(wb)
        wb.save(file_name)
    except PermissionError as exc:
        raise PermissionError(
            "Excel file is open. Please close Shop_POS_Final_System.xlsx and run again."
        ) from exc


def reorder_workbook_sheets(wb) -> None:
    preferred = [
        DAILY_ENTRY_SHEET,
        SHEET_DASHBOARD,
        SHEET_CONTROL,
        SHEET_CASH_CONTROL,
        SHEET_VENDOR_BILLS,
        SHEET_CUSTOMER_RECOVERY,
        SHEET_VENDOR_PAYMENTS,
        SHEET_CUSTOMER_PAYMENTS,
        SHEET_VENDOR_MASTER,
        SHEET_CUSTOMER_MASTER,
        SHEET_LEDGERS_VENDOR,
        SHEET_LEDGERS_CUSTOMER,
        "Guide",
        SHEET_LISTS,
    ]
    sheets = {ws.title: ws for ws in wb.worksheets}
    ordered = [sheets[name] for name in preferred if name in sheets]
    ordered.extend(ws for ws in wb.worksheets if ws.title not in preferred)
    wb._sheets = ordered


def rebuild_ledgers(file_name: str = FILE_NAME) -> Dict[str, Any]:
    """
    Reads source sheets, rebuilds searchable ledgers, and saves them to Excel.
    """
    vendor_df = load_vendor_bills(file_name)
    customer_df = load_customer_recovery(file_name)

    vendor_ledger = build_vendor_ledger(vendor_df)
    customer_ledger = build_customer_ledger(customer_df)

    wb = load_workbook(file_name)
    save_dataframe_to_sheet(wb, SHEET_LEDGERS_VENDOR, vendor_ledger)
    save_dataframe_to_sheet(wb, SHEET_LEDGERS_CUSTOMER, customer_ledger)
    reorder_workbook_sheets(wb)
    save_workbook(wb, file_name)

    return {
        "vendor_ledger_rows": len(vendor_ledger),
        "customer_ledger_rows": len(customer_ledger),
    }


# ==========================================
# SEARCH FUNCTIONS
# ==========================================

def search_vendor_ledger(
    query: str,
    file_name: str = FILE_NAME,
) -> pd.DataFrame:
    """
    Search vendor ledger by vendor name, vendor id, product, or bill id.
    """
    ledger = build_vendor_ledger(load_vendor_bills(file_name))
    if ledger.empty:
        return ledger

    q = clean_text(query).lower()
    if not q:
        return ledger

    mask = (
        ledger["Vendor Name"].astype(str).str.lower().str.contains(q, na=False)
        | ledger["Vendor ID"].astype(str).str.lower().str.contains(q, na=False)
        | ledger["Product"].astype(str).str.lower().str.contains(q, na=False)
        | ledger["Bill ID"].astype(str).str.lower().str.contains(q, na=False)
    )
    return ledger.loc[mask].copy()


def search_customer_ledger(
    query: str,
    file_name: str = FILE_NAME,
) -> pd.DataFrame:
    """
    Search customer ledger by customer name, customer id, area, or phone.
    """
    ledger = build_customer_ledger(load_customer_recovery(file_name))
    if ledger.empty:
        return ledger

    q = clean_text(query).lower()
    if not q:
        return ledger

    mask = (
        ledger["Customer Name"].astype(str).str.lower().str.contains(q, na=False)
        | ledger["Customer ID"].astype(str).str.lower().str.contains(q, na=False)
        | ledger["Bill ID"].astype(str).str.lower().str.contains(q, na=False)
        | ledger["Area"].astype(str).str.lower().str.contains(q, na=False)
        | ledger["Phone"].astype(str).str.lower().str.contains(q, na=False)
    )
    return ledger.loc[mask].copy()


# ==========================================
# SINGLE PARTY HISTORY
# ==========================================

def get_vendor_history(vendor_query: str, file_name: str = FILE_NAME) -> pd.DataFrame:
    return search_vendor_ledger(vendor_query, file_name=file_name)


def get_customer_history(customer_query: str, file_name: str = FILE_NAME) -> pd.DataFrame:
    return search_customer_ledger(customer_query, file_name=file_name)


# ==========================================
# STANDALONE TEST
# ==========================================

if __name__ == "__main__":
    result = rebuild_ledgers()

    print("ledger_engine ok ✅")
    print("Vendor ledger rows:", result["vendor_ledger_rows"])
    print("Customer ledger rows:", result["customer_ledger_rows"])
