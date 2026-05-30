# summary_engine.py

from __future__ import annotations

import datetime as dt
from typing import Any, Dict, List, Optional

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter

from config import (
    FILE_NAME,
    SHEET_CASH_CONTROL,
    SHEET_CUSTOMER_RECOVERY,
    SHEET_DASHBOARD,
    SHEET_VENDOR_MASTER,
    SHEET_VENDOR_BILLS,
    OWNER_NUMBER,
)
from whatsapp import send_owner_summary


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
        if text == "" or text.startswith("="):
            return default
        return float(text)
    except Exception:
        return default


def to_date(value: Any) -> Optional[dt.date]:
    parsed = pd.to_datetime(value, errors="coerce", dayfirst=True)
    if pd.isna(parsed):
        return None
    return parsed.date()


def date_to_str(value: Optional[dt.date]) -> str:
    if not value:
        return ""
    return value.strftime("%d-%m-%Y")


def get_header_map(ws) -> Dict[str, int]:
    return {
        clean_text(ws.cell(1, col).value): col
        for col in range(1, ws.max_column + 1)
        if clean_text(ws.cell(1, col).value)
    }


def set_cell(ws, headers: Dict[str, int], row: int, header: str, value: Any) -> None:
    col = headers.get(header)
    if col:
        ws.cell(row=row, column=col).value = value


def save_workbook(wb, file_name: str) -> None:
    try:
        from workbook_ui import apply_workbook_ui
        apply_workbook_ui(wb)
        wb.save(file_name)
    except PermissionError as exc:
        raise PermissionError(
            "Excel file is open. Please close Shop_POS_Final_System.xlsx and run again."
        ) from exc


def ensure_numeric(df: pd.DataFrame, columns: List[str]) -> pd.DataFrame:
    for col in columns:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
    return df


def drop_empty_business_rows(df: pd.DataFrame, key_columns: List[str]) -> pd.DataFrame:
    keys = [col for col in key_columns if col in df.columns]
    if keys:
        df = df.dropna(how="all", subset=keys).copy()
    return df


def load_vendor_bills(file_name: str = FILE_NAME) -> pd.DataFrame:
    df = pd.read_excel(file_name, sheet_name=SHEET_VENDOR_BILLS)
    df.columns = [clean_text(c) for c in df.columns]
    df = drop_empty_business_rows(df, ["Bill ID", "Vendor ID", "Vendor Name"])
    return ensure_numeric(
        df,
        ["Bill Amount", "Paid Amount", "Remaining", "Daily Target", "Payment Cycle Days", "Overdue Days"],
    )


def load_customer_recovery(file_name: str = FILE_NAME) -> pd.DataFrame:
    df = pd.read_excel(file_name, sheet_name=SHEET_CUSTOMER_RECOVERY)
    df.columns = [clean_text(c) for c in df.columns]
    df = drop_empty_business_rows(df, ["Bill ID", "Customer ID", "Customer Name"])
    return ensure_numeric(df, ["Bill Amount", "Paid", "Remaining", "Overdue Days"])


def load_cash_control(file_name: str = FILE_NAME) -> pd.DataFrame:
    df = pd.read_excel(file_name, sheet_name=SHEET_CASH_CONTROL)
    df.columns = [clean_text(c) for c in df.columns]
    df = drop_empty_business_rows(df, ["Date", "Opening Cash", "Cash Purchase", "Expenses", "Closing Cash", "Reserve Cash"])
    return ensure_numeric(df, ["Opening Cash", "Cash Purchase", "Expenses", "Closing Cash", "Reserve Cash", "Available Cash"])


def load_vendor_master(file_name: str = FILE_NAME) -> pd.DataFrame:
    try:
        df = pd.read_excel(file_name, sheet_name=SHEET_VENDOR_MASTER)
    except Exception:
        return pd.DataFrame()
    df.columns = [clean_text(c) for c in df.columns]
    if "Vendor ID" in df.columns:
        df = df.dropna(how="all", subset=["Vendor ID", "Vendor Name"]).copy()
    return df


def calculate_cash_row(row: pd.Series) -> Dict[str, float]:
    opening = to_number(row.get("Opening Cash", 0))
    purchase = to_number(row.get("Cash Purchase", 0))
    expenses = to_number(row.get("Expenses", 0))
    reserve = to_number(row.get("Reserve Cash", 0))
    closing = round(opening - purchase - expenses, 2)
    available = round(max(closing - reserve, 0), 2)
    return {"closing_cash": closing, "available_cash": available}


def get_available_cash(cash_df: pd.DataFrame) -> int:
    if cash_df.empty:
        return 0
    cash = calculate_cash_row(cash_df.iloc[-1])
    return int(cash["available_cash"])


def refresh_workbook_calculations(file_name: str = FILE_NAME) -> Dict[str, Any]:
    wb = load_workbook(file_name)
    today = dt.date.today()

    if SHEET_VENDOR_BILLS in wb.sheetnames:
        ws = wb[SHEET_VENDOR_BILLS]
        h = get_header_map(ws)
        for row in range(2, ws.max_row + 1):
            if not clean_text(ws.cell(row, h.get("Vendor Name", 1)).value):
                continue
            bill_amount = to_number(ws.cell(row, h.get("Bill Amount", 1)).value)
            paid_amount = to_number(ws.cell(row, h.get("Paid Amount", 1)).value)
            cycle_days = int(to_number(ws.cell(row, h.get("Payment Cycle Days", 1)).value))
            payment_type = clean_text(ws.cell(row, h.get("Payment Type", 1)).value)
            start_date = to_date(ws.cell(row, h.get("Start Date", h.get("Date", 1))).value)

            remaining = round(max(bill_amount - paid_amount, 0), 2)
            daily_target = round(bill_amount / cycle_days, 2) if payment_type == "Cycle" and cycle_days > 0 else 0
            expected_clear = start_date + dt.timedelta(days=cycle_days) if payment_type == "Cycle" and start_date and cycle_days > 0 else None
            overdue = max((today - expected_clear).days, 0) if expected_clear and remaining > 0 else 0

            set_cell(ws, h, row, "Daily Target", daily_target)
            set_cell(ws, h, row, "Remaining", remaining)
            set_cell(ws, h, row, "Bill Status", "Paid" if remaining <= 0 else "Pending")
            set_cell(ws, h, row, "Expected Clear Date", date_to_str(expected_clear))
            set_cell(ws, h, row, "Overdue Days", overdue)

    if SHEET_CUSTOMER_RECOVERY in wb.sheetnames:
        ws = wb[SHEET_CUSTOMER_RECOVERY]
        h = get_header_map(ws)
        for row in range(2, ws.max_row + 1):
            if not clean_text(ws.cell(row, h.get("Customer Name", 1)).value):
                continue
            bill_amount = to_number(ws.cell(row, h.get("Bill Amount", 1)).value)
            paid = to_number(ws.cell(row, h.get("Paid", 1)).value)
            due_date = to_date(ws.cell(row, h.get("Due Date", 1)).value)
            remaining = round(max(bill_amount - paid, 0), 2)
            overdue = max((today - due_date).days, 0) if due_date and remaining > 0 else 0
            set_cell(ws, h, row, "Remaining", remaining)
            set_cell(ws, h, row, "Overdue Days", overdue)
            set_cell(ws, h, row, "Status", "Paid" if remaining <= 0 else "Pending")

    if SHEET_CASH_CONTROL in wb.sheetnames:
        ws = wb[SHEET_CASH_CONTROL]
        h = get_header_map(ws)
        for row in range(2, ws.max_row + 1):
            if not any(clean_text(ws.cell(row, h.get(col, 1)).value) for col in ["Date", "Opening Cash", "Cash Purchase", "Expenses", "Reserve Cash"] if col in h):
                continue
            values = {
                col: ws.cell(row, h[col]).value
                for col in h
            }
            cash = calculate_cash_row(pd.Series(values))
            set_cell(ws, h, row, "Closing Cash", cash["closing_cash"])
            set_cell(ws, h, row, "Available Cash", cash["available_cash"])

    save_workbook(wb, file_name)
    summary = generate_owner_summary(file_name, update_dashboard=False)
    update_dashboard_sheet(file_name, summary)
    return summary


def get_vendor_summary(vendor_df: pd.DataFrame) -> Dict[str, Any]:
    if vendor_df.empty:
        return {
            "total_bill": 0,
            "total_paid": 0,
            "total_remaining": 0,
            "pending_count": 0,
            "paid_count": 0,
            "cycle_count": 0,
            "sale_based_count": 0,
            "overdue_count": 0,
            "daily_target_total": 0,
        }

    remaining = vendor_df.get("Remaining", pd.Series(dtype=float))
    payment_type = vendor_df.get("Payment Type", pd.Series(dtype=str)).astype(str).str.lower()
    return {
        "total_bill": float(vendor_df.get("Bill Amount", pd.Series(dtype=float)).sum()),
        "total_paid": float(vendor_df.get("Paid Amount", pd.Series(dtype=float)).sum()),
        "total_remaining": float(remaining.sum()),
        "pending_count": int((remaining > 0).sum()),
        "paid_count": int((remaining <= 0).sum()),
        "cycle_count": int((payment_type == "cycle").sum()),
        "sale_based_count": int((payment_type == "sale based").sum()),
        "overdue_count": int(((vendor_df.get("Overdue Days", 0) > 0) & (remaining > 0)).sum()),
        "daily_target_total": float(vendor_df.loc[remaining > 0, "Daily Target"].sum()) if "Daily Target" in vendor_df.columns else 0,
    }


def get_tomorrow_forecast(vendor_df: pd.DataFrame, vendor_master_df: pd.DataFrame, available_cash: float) -> Dict[str, Any]:
    tomorrow = dt.date.today() + dt.timedelta(days=1)
    tomorrow_name = tomorrow.strftime("%A")
    if vendor_df.empty:
        return {"date": tomorrow, "vendor_count": 0, "cash_needed": 0, "available_cash": available_cash, "ratio": 1.0, "partial_vendors": []}
    open_df = vendor_df[vendor_df.get("Remaining", 0) > 0].copy()
    if open_df.empty:
        return {"date": tomorrow, "vendor_count": 0, "cash_needed": 0, "available_cash": available_cash, "ratio": 1.0, "partial_vendors": []}
    due_ids = set()
    if not vendor_master_df.empty and "Vendor ID" in vendor_master_df.columns:
        for _, row in vendor_master_df.iterrows():
            visit_days = clean_text(row.get("Visit Days")).lower()
            visit_type = clean_text(row.get("Visit Type")).lower()
            if tomorrow_name.lower() in visit_days or "daily" in visit_type or "every" in visit_type:
                due_ids.add(clean_text(row.get("Vendor ID")).upper())
    due_df = open_df[open_df.get("Vendor ID", pd.Series(dtype=str)).astype(str).str.upper().isin(due_ids)] if due_ids else open_df
    cash_needed = float(due_df.get("Daily Target", pd.Series(dtype=float)).sum()) if "Daily Target" in due_df.columns else float(due_df.get("Remaining", pd.Series(dtype=float)).sum())
    ratio = calculate_cash_ratio(available_cash, cash_needed)
    partial = []
    if ratio < 1 and not due_df.empty:
        grouped = due_df.groupby(["Vendor ID", "Vendor Name"], dropna=False)["Daily Target"].sum() if "Daily Target" in due_df.columns else due_df.groupby(["Vendor ID", "Vendor Name"], dropna=False)["Remaining"].sum()
        for (vendor_id, vendor_name), amount in grouped.items():
            partial.append({"vendor_id": vendor_id, "vendor_name": vendor_name, "required": float(amount), "suggested": round(float(amount) * ratio, 2)})
    return {"date": tomorrow, "vendor_count": int(due_df["Vendor ID"].nunique()) if "Vendor ID" in due_df.columns else 0, "cash_needed": cash_needed, "available_cash": available_cash, "ratio": ratio, "partial_vendors": partial}


def get_customer_summary(customer_df: pd.DataFrame) -> Dict[str, Any]:
    if customer_df.empty:
        return {
            "total_bill": 0,
            "total_paid": 0,
            "total_remaining": 0,
            "pending_count": 0,
            "paid_count": 0,
            "overdue_count": 0,
        }

    remaining = customer_df.get("Remaining", pd.Series(dtype=float))
    return {
        "total_bill": float(customer_df.get("Bill Amount", pd.Series(dtype=float)).sum()),
        "total_paid": float(customer_df.get("Paid", pd.Series(dtype=float)).sum()),
        "total_remaining": float(remaining.sum()),
        "pending_count": int((remaining > 0).sum()),
        "paid_count": int((remaining <= 0).sum()),
        "overdue_count": int(((customer_df.get("Overdue Days", 0) > 0) & (remaining > 0)).sum()),
    }


def calculate_cash_ratio(available_cash: float, total_vendor_target: float) -> float:
    if total_vendor_target <= 0:
        return 1.0
    if available_cash >= total_vendor_target:
        return 1.0
    return max(available_cash / total_vendor_target, 0.0)


def build_owner_summary_message(
    vendor_summary: Dict[str, Any],
    customer_summary: Dict[str, Any],
    available_cash: int,
    ratio: float,
    forecast: Optional[Dict[str, Any]] = None,
) -> str:
    ratio_percent = round(ratio * 100, 2)
    forecast = forecast or {}
    forecast_text = f"""
TOMORROW FORECAST
Date: {date_to_str(forecast.get("date")) if forecast.get("date") else ""}
Expected vendor visits: {int(forecast.get("vendor_count", 0))}
Cash needed: {int(forecast.get("cash_needed", 0))}
Available cash: {int(forecast.get("available_cash", available_cash))}
Possible payment ratio: {round(float(forecast.get("ratio", 1)) * 100, 2)}%
"""

    return f"""DAILY BUSINESS SUMMARY

Date: {date_to_str(dt.date.today())}

CUSTOMER RECOVERY
Customers with balance: {int(customer_summary["pending_count"])}
Total customer bill: {int(customer_summary["total_bill"])}
Total customer paid: {int(customer_summary["total_paid"])}
Customer remaining: {int(customer_summary["total_remaining"])}
Overdue customers: {int(customer_summary["overdue_count"])}

VENDOR STATUS
Vendors with balance: {int(vendor_summary["pending_count"])}
Total vendor bill: {int(vendor_summary["total_bill"])}
Total vendor paid: {int(vendor_summary["total_paid"])}
Vendor remaining: {int(vendor_summary["total_remaining"])}
Cycle bills: {int(vendor_summary["cycle_count"])}
Sale based bills: {int(vendor_summary["sale_based_count"])}
Overdue vendors: {int(vendor_summary["overdue_count"])}

CASH STATUS
Available cash: {int(available_cash)}
Vendor target today: {int(vendor_summary["daily_target_total"])}
Distribution ratio: {ratio_percent}%

{forecast_text}

FINAL TOTALS
Customer recovery: {int(customer_summary["total_remaining"])}
Vendor remaining: {int(vendor_summary["total_remaining"])}
"""


def generate_owner_summary(file_name: str = FILE_NAME, update_dashboard: bool = False) -> Dict[str, Any]:
    vendor_df = load_vendor_bills(file_name)
    customer_df = load_customer_recovery(file_name)
    cash_df = load_cash_control(file_name)
    vendor_master_df = load_vendor_master(file_name)
    available_cash = get_available_cash(cash_df)
    vendor_summary = get_vendor_summary(vendor_df)
    customer_summary = get_customer_summary(customer_df)
    ratio = calculate_cash_ratio(available_cash, vendor_summary["daily_target_total"])
    forecast = get_tomorrow_forecast(vendor_df, vendor_master_df, available_cash)
    message = build_owner_summary_message(vendor_summary, customer_summary, available_cash, ratio, forecast)
    result = {
        "available_cash": available_cash,
        "vendor_summary": vendor_summary,
        "customer_summary": customer_summary,
        "ratio": ratio,
        "forecast": forecast,
        "message": message,
    }
    if update_dashboard:
        update_dashboard_sheet(file_name, result)
    return result


def update_dashboard_sheet(file_name: str, summary: Dict[str, Any]) -> None:
    wb = load_workbook(file_name)
    if SHEET_DASHBOARD not in wb.sheetnames:
        wb.create_sheet(SHEET_DASHBOARD)
    ws = wb[SHEET_DASHBOARD]
    ws.delete_rows(1, ws.max_row)

    rows = [
        ("SHOP POS SYSTEM DASHBOARD", ""),
        ("Last Refresh", date_to_str(dt.date.today())),
        ("Available Cash", summary["available_cash"]),
        ("Vendor Remaining", summary["vendor_summary"]["total_remaining"]),
        ("Vendor Target Today", summary["vendor_summary"]["daily_target_total"]),
        ("Vendor Distribution Ratio", f'{round(summary["ratio"] * 100, 2)}%'),
        ("Customer Remaining", summary["customer_summary"]["total_remaining"]),
        ("Vendors With Balance", summary["vendor_summary"]["pending_count"]),
        ("Customers With Balance", summary["customer_summary"]["pending_count"]),
        ("Tomorrow Vendor Visits", summary.get("forecast", {}).get("vendor_count", 0)),
        ("Tomorrow Cash Needed", summary.get("forecast", {}).get("cash_needed", 0)),
        ("Tomorrow Payment Ratio", f'{round(float(summary.get("forecast", {}).get("ratio", 1)) * 100, 2)}%'),
        ("Run Night Update", "Double-click Night_Run.bat"),
        ("Run Morning Reminders", "Double-click Morning_Run.bat"),
    ]
    for row_idx, row_values in enumerate(rows, start=1):
        for col_idx, value in enumerate(row_values, start=1):
            ws.cell(row_idx, col_idx).value = value

    header_fill = PatternFill("solid", fgColor="1F4E78")
    light_fill = PatternFill("solid", fgColor="EAF2F8")
    thin = Side(style="thin", color="D9E2F3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=2):
        for cell in row:
            cell.font = Font(name="Calibri", size=11)
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            cell.protection = Protection(locked=True)
    ws["A1"].font = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    ws["B1"].font = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    ws["A1"].fill = header_fill
    ws["B1"].fill = header_fill
    for row in range(2, ws.max_row + 1):
        ws.cell(row, 1).font = Font(name="Calibri", size=11, bold=True)
        ws.cell(row, 1).fill = light_fill
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 32
    ws.sheet_view.showGridLines = False
    ws.protection.sheet = True
    ws.protection.password = "pos"
    save_workbook(wb, file_name)


def send_daily_summary(file_name: str = FILE_NAME, owner_number: str = OWNER_NUMBER) -> Dict[str, Any]:
    result = generate_owner_summary(file_name=file_name, update_dashboard=True)
    send_owner_summary(owner_number, result["message"])
    return result


if __name__ == "__main__":
    result = generate_owner_summary(update_dashboard=True)
    print("summary_engine ok")
    print(result["message"])
