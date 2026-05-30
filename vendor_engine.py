# vendor_engine.py

from __future__ import annotations

import datetime as dt
import re
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
from openpyxl import load_workbook

from config import (
    FILE_NAME,
    SHEET_VENDOR_BILLS,
    SHEET_VENDOR_PAYMENTS,
    SHEET_VENDOR_MASTER,
    ACTION_NEW_BILL,
    ACTION_PAID,
    ACTION_RETURN,
)
from whatsapp import send_vendor_message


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


def to_int(value: Any, default: int = 0) -> int:
    try:
        return int(round(to_number(value, default), 0))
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


def add_days(value: Optional[dt.date], days: int) -> str:
    if not value:
        return ""
    return date_to_str(value + dt.timedelta(days=days))


def get_header_map(ws) -> Dict[str, int]:
    header_map: Dict[str, int] = {}
    for col in range(1, ws.max_column + 1):
        header = clean_text(ws.cell(1, col).value)
        if header:
            header_map[header] = col
    return header_map


def set_cell(ws, header_map: Dict[str, int], row: int, header: str, value: Any) -> None:
    col = header_map.get(header)
    if col is not None:
        ws.cell(row=row, column=col).value = value


def next_data_row(ws) -> int:
    for row in range(ws.max_row, 1, -1):
        for col in range(1, ws.max_column + 1):
            value = ws.cell(row=row, column=col).value
            if value not in (None, ""):
                return row + 1
    return 2


def next_id_from_sheet(ws, id_header: str, prefix: str) -> str:
    header_map = get_header_map(ws)
    col = header_map.get(id_header)
    max_num = 0

    if col is not None:
        for r in range(2, ws.max_row + 1):
            raw = clean_text(ws.cell(r, col).value)
            if not raw:
                continue
            m = re.search(r"(\d+)$", raw)
            if m:
                max_num = max(max_num, int(m.group(1)))

    return f"{prefix}{max_num + 1:03d}"


def next_transaction_id(ws, prefix: str = "VP") -> str:
    return next_id_from_sheet(ws, "Transaction ID", prefix)


def require_bill_id(entry: Dict[str, Any]) -> str:
    bill_id = clean_text(entry.get("bill_id", ""))
    if not bill_id:
        row = entry.get("row_number", "")
        location = f" row {row}" if row else ""
        raise ValueError(f"Bill ID is required for Vendor entry{location}.")
    return bill_id


def optional_bill_id(entry: Dict[str, Any]) -> str:
    return clean_text(entry.get("bill_id", ""))


def payment_log_note(base: str, notes: str, allocated_bill_id: str = "") -> str:
    parts = [base]
    if allocated_bill_id:
        parts.append(f"Bill ID {allocated_bill_id}")
    if clean_text(notes):
        parts.append(clean_text(notes))
    return " | ".join(parts)


def normalize_vendor_match(df: pd.DataFrame, vendor_id: str, vendor_name: str) -> pd.Series:
    vendor_id = clean_text(vendor_id).upper()
    vendor_name = clean_text(vendor_name).lower()

    party_id = df.get("Vendor ID", pd.Series([""] * len(df))).astype(str).str.upper()
    party_name = df.get("Vendor Name", pd.Series([""] * len(df))).astype(str).str.lower()

    mask = pd.Series([False] * len(df))
    if vendor_id:
        mask = mask | (party_id == vendor_id)
    if vendor_name:
        mask = mask | (party_name == vendor_name)

    return mask


def lookup_vendor_phone(df: pd.DataFrame, vendor_id: str, vendor_name: str) -> str:
    if df.empty:
        return ""

    mask = normalize_vendor_match(df, vendor_id, vendor_name)
    if not mask.any():
        return ""

    rows = df.loc[mask]
    if "Phone" not in rows.columns:
        return ""

    for phone in rows["Phone"].tolist():
        phone = clean_text(phone)
        if phone:
            return phone

    return ""


def save_workbook(wb, file_name: str) -> None:
    try:
        from workbook_ui import apply_workbook_ui
        apply_workbook_ui(wb)
        wb.save(file_name)
    except PermissionError as exc:
        raise PermissionError(
            "Excel file is open. Please close Shop_POS_Final_System.xlsx and run again."
        ) from exc


def ensure_vendor_master_record(wb, entry: Dict[str, Any], phone: str = "") -> None:
    if SHEET_VENDOR_MASTER not in wb.sheetnames:
        return
    ws = wb[SHEET_VENDOR_MASTER]
    headers = get_header_map(ws)
    vendor_id = clean_text(entry.get("party_id")).upper()
    vendor_name = clean_text(entry.get("party_name"))
    if not vendor_id or not vendor_name:
        return
    id_col = headers.get("Vendor ID")
    existing_row = None
    if id_col:
        for row in range(2, ws.max_row + 1):
            if clean_text(ws.cell(row, id_col).value).upper() == vendor_id:
                existing_row = row
                break
    row = existing_row or next_data_row(ws)
    set_cell(ws, headers, row, "Vendor ID", vendor_id)
    set_cell(ws, headers, row, "Vendor Name", vendor_name)
    set_cell(ws, headers, row, "Phone", phone or clean_text(entry.get("phone")))
    set_cell(ws, headers, row, "Visit Type", clean_text(entry.get("visit_type", "")) or "As Needed")
    set_cell(ws, headers, row, "Visit Days", clean_text(entry.get("visit_days", "")))
    set_cell(ws, headers, row, "Visit Frequency", clean_text(entry.get("visit_frequency", "")))
    set_cell(ws, headers, row, "Default Cycle", to_int(entry.get("cycle", 0), 0))
    set_cell(ws, headers, row, "Priority", clean_text(entry.get("priority", "")) or "Medium")
    set_cell(ws, headers, row, "Notes", clean_text(entry.get("notes", "")))


def ensure_numeric_columns(df: pd.DataFrame) -> pd.DataFrame:
    numeric_cols = [
        "Bill Amount",
        "Paid Amount",
        "Remaining",
        "Daily Target",
        "Payment Cycle Days",
        "Quantity",
        "Auto Payment Received",
        "Balance Limit",
    ]
    for col in numeric_cols:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
    return df


def ensure_text_columns(df: pd.DataFrame) -> pd.DataFrame:
    text_cols = [
        "Bill ID",
        "Vendor ID",
        "Vendor Name",
        "Phone",
        "Product Name",
        "Payment Type",
        "Bill Status",
        "Start Date",
        "Expected Clear Date",
        "Stock Priority",
        "Notes",
        "Last Payment Date",
    ]
    for col in text_cols:
        if col in df.columns:
            df[col] = df[col].apply(clean_text).astype("object")
    return df


def get_vendor_bills_df(file_name: str = FILE_NAME) -> pd.DataFrame:
    df = pd.read_excel(file_name, sheet_name=SHEET_VENDOR_BILLS)
    df.columns = [clean_text(c) for c in df.columns]
    key_cols = [c for c in ["Bill ID", "Vendor ID", "Vendor Name"] if c in df.columns]
    if key_cols:
        df = df.dropna(how="all", subset=key_cols).copy()
    df = ensure_numeric_columns(df)
    df = ensure_text_columns(df)
    return df


def append_payment_log(
    ws,
    header_map: Dict[str, int],
    date_value: Any,
    vendor_id: str,
    vendor_name: str,
    amount: float,
    action: str,
    bill_id: str = "",
    transaction_id: str = "",
    payment_method: str = "",
    notes: str = "",
) -> None:
    row = next_data_row(ws)
    set_cell(ws, header_map, row, "Transaction ID", transaction_id or next_transaction_id(ws))
    set_cell(ws, header_map, row, "Date", date_value)
    set_cell(ws, header_map, row, "Vendor ID", vendor_id)
    set_cell(ws, header_map, row, "Vendor Name", vendor_name)
    set_cell(ws, header_map, row, "Bill ID", bill_id)
    set_cell(ws, header_map, row, "Action", action)
    set_cell(ws, header_map, row, "Reference", bill_id)
    set_cell(ws, header_map, row, "Amount Paid", round(amount, 2))
    set_cell(ws, header_map, row, "Payment Method", payment_method)
    set_cell(ws, header_map, row, "Notes", notes)


def build_vendor_message(
    vendor_name: str,
    vendor_phone: str,
    vendor_rows: pd.DataFrame,
    suggested_payment: float,
    payment_ratio_percent: float,
    payment_date: Optional[dt.date],
) -> str:
    lines = []
    total_remaining = 0

    for _, row in vendor_rows.iterrows():
        bill_id = clean_text(row.get("Bill ID", ""))
        product = clean_text(row.get("Product Name", ""))
        bill_amount = int(to_number(row.get("Bill Amount", 0)))
        paid_amount = int(to_number(row.get("Paid Amount", 0)))
        remaining = int(to_number(row.get("Remaining", 0)))
        payment_type = clean_text(row.get("Payment Type", ""))
        cycle_days = int(to_number(row.get("Payment Cycle Days", 0)))
        daily_target = int(to_number(row.get("Daily Target", 0)))

        total_remaining += remaining

        if payment_type == "Cycle":
            lines.append(
                f"""{product} Bill

Bill ID:
{bill_id}

Bill Amount:
{bill_amount}

Paid:
{paid_amount}

Remaining:
{remaining}

Cycle:
{cycle_days} Days

Daily Target:
{daily_target}

Suggested Payment Today:
{daily_target if payment_ratio_percent >= 100 else int(round(daily_target * (payment_ratio_percent / 100.0), 0))}

━━━━━━━━━━━━━━"""
            )
        else:
            lines.append(
                f"""{product} Bill

Bill ID:
{bill_id}

Bill Amount:
{bill_amount}

Paid:
{paid_amount}

Remaining:
{remaining}

Payment Type:
Sale Based

━━━━━━━━━━━━━━"""
            )

    payment_date_str = date_to_str(payment_date) if payment_date else ""

    return f"""Assalamualaikum {vendor_name}

📊 ACCOUNT UPDATE

{chr(10).join(lines)}

💰 TOTAL REMAINING:
{int(total_remaining)}

💵 TODAY SUGGESTED PAYMENT:
{int(round(suggested_payment, 0))}

📊 PAYMENT RATIO:
{round(payment_ratio_percent, 2)}%

📅 Payment Date:
{payment_date_str}

Thank you for your business 🤝"""


def calculate_vendor_distribution(
    vendor_df: pd.DataFrame,
    available_cash: float,
) -> Tuple[pd.DataFrame, float, float]:
    updated = vendor_df.copy()
    if updated.empty:
        updated["Today Target"] = []
        updated["Suggested Payment"] = []
        return updated, 0.0, 1.0

    active_mask = updated["Remaining"] > 0
    cycle_mask = updated["Payment Type"].astype(str).str.lower().eq("cycle")
    target = updated.get("Daily Target", pd.Series([0] * len(updated))).clip(lower=0)
    remaining = updated.get("Remaining", pd.Series([0] * len(updated))).clip(lower=0)

    updated["Today Target"] = 0.0
    updated.loc[active_mask & cycle_mask, "Today Target"] = pd.concat(
        [target, remaining],
        axis=1,
    ).min(axis=1)

    total_target = round(float(updated["Today Target"].sum()), 2)
    ratio = 1.0
    if total_target > 0 and available_cash < total_target:
        ratio = max(float(available_cash) / total_target, 0.0)

    updated["Suggested Payment"] = (updated["Today Target"] * ratio).round(2)
    return updated, total_target, ratio


def send_morning_vendor_reminders(
    file_name: str = FILE_NAME,
    available_cash: float = 0,
    send_messages: bool = True,
) -> Dict[str, Any]:
    vendor_df = get_vendor_bills_df(file_name)
    vendor_df, total_target, ratio = calculate_vendor_distribution(vendor_df, available_cash)

    open_rows = vendor_df[vendor_df["Remaining"] > 0].copy()
    results = {
        "processed": 0,
        "vendors": [],
        "messages": [],
        "leftovers": [],
        "total_target": total_target,
        "ratio": ratio,
    }

    if open_rows.empty:
        return results

    for (vendor_id, vendor_name), rows in open_rows.groupby(["Vendor ID", "Vendor Name"], dropna=False):
        display_id = clean_text(vendor_id).upper()
        display_name = clean_text(vendor_name)
        phone = lookup_vendor_phone(vendor_df, display_id, display_name)
        suggested = round(float(rows.get("Suggested Payment", pd.Series(dtype=float)).sum()), 2)

        message = build_vendor_message(
            vendor_name=display_name,
            vendor_phone=phone,
            vendor_rows=rows,
            suggested_payment=suggested,
            payment_ratio_percent=ratio * 100,
            payment_date=dt.date.today(),
        )

        results["vendors"].append(
            {
                "vendor_id": display_id,
                "vendor_name": display_name,
                "phone": phone,
                "total_remaining": round(float(rows["Remaining"].sum()), 2),
                "suggested_payment": suggested,
                "message": message,
            }
        )
        results["messages"].append(message)

        if send_messages and phone:
            sent = send_vendor_message(phone, display_name, message)
            if sent is False:
                results["leftovers"].append(
                    {
                        "vendor": display_name,
                        "action": "WhatsApp",
                        "leftover": "Message not sent",
                    }
                )

        results["processed"] += 1

    return results


def send_single_vendor_message(
    query: str,
    file_name: str = FILE_NAME,
    available_cash: float = 0,
    send_messages: bool = True,
) -> Dict[str, Any]:
    vendor_df = get_vendor_bills_df(file_name)
    vendor_df, total_target, ratio = calculate_vendor_distribution(vendor_df, available_cash)
    q = clean_text(query).lower()
    if vendor_df.empty or not q:
        return {"processed": 0, "vendors": [], "messages": [], "leftovers": [], "total_target": total_target, "ratio": ratio}

    mask = (
        vendor_df.get("Vendor ID", pd.Series(dtype=str)).astype(str).str.lower().str.contains(q, na=False)
        | vendor_df.get("Vendor Name", pd.Series(dtype=str)).astype(str).str.lower().str.contains(q, na=False)
        | vendor_df.get("Bill ID", pd.Series(dtype=str)).astype(str).str.lower().str.contains(q, na=False)
    )
    rows = vendor_df.loc[mask & (vendor_df["Remaining"] > 0)].copy()
    result = {"processed": 0, "vendors": [], "messages": [], "leftovers": [], "total_target": total_target, "ratio": ratio}
    if rows.empty:
        return result

    first = rows.iloc[0]
    display_id = clean_text(first.get("Vendor ID", "")).upper()
    display_name = clean_text(first.get("Vendor Name", ""))
    phone = lookup_vendor_phone(vendor_df, display_id, display_name)
    suggested = round(float(rows.get("Suggested Payment", pd.Series(dtype=float)).sum()), 2)
    message = build_vendor_message(display_name, phone, rows, suggested, ratio * 100, dt.date.today())
    result["vendors"].append(
        {
            "vendor_id": display_id,
            "vendor_name": display_name,
            "phone": phone,
            "total_remaining": round(float(rows["Remaining"].sum()), 2),
            "suggested_payment": suggested,
            "message": message,
        }
    )
    result["messages"].append(message)
    if send_messages and phone:
        sent = send_vendor_message(phone, display_name, message)
        if sent is False:
            result["leftovers"].append({"vendor": display_name, "action": "WhatsApp", "leftover": "Message not sent"})
    result["processed"] = 1
    return result


# ==========================================
# VENDOR NEW BILL
# ==========================================

def add_vendor_bill(
    ws,
    header_map: Dict[str, int],
    entry: Dict[str, Any],
    phone: str = "",
) -> int:
    row = next_data_row(ws)
    today = entry.get("date") or dt.date.today()
    amount = round(to_number(entry.get("amount", 0)), 2)
    cycle = to_int(entry.get("cycle", 0), 0)

    bill_id = require_bill_id(entry)
    vendor_id = clean_text(entry.get("party_id", "")).upper()
    if not vendor_id:
        vendor_id = next_id_from_sheet(ws, "Vendor ID", "V")
        entry["party_id"] = vendor_id

    payment_type = "Cycle" if cycle > 0 else "Sale Based"
    daily_target = round(amount / cycle, 2) if cycle > 0 else 0
    expected_clear = add_days(today, cycle) if cycle > 0 else ""

    set_cell(ws, header_map, row, "Bill ID", bill_id)
    set_cell(ws, header_map, row, "Date", date_to_str(today))
    set_cell(ws, header_map, row, "Vendor ID", vendor_id)
    set_cell(ws, header_map, row, "Vendor Name", entry.get("party_name", ""))
    set_cell(ws, header_map, row, "Phone", phone)
    set_cell(ws, header_map, row, "Product Name", entry.get("product", ""))
    set_cell(ws, header_map, row, "Quantity", 1)
    set_cell(ws, header_map, row, "Bill Amount", amount)
    set_cell(ws, header_map, row, "Payment Type", payment_type)
    set_cell(ws, header_map, row, "Payment Cycle Days", cycle)
    set_cell(ws, header_map, row, "Daily Target", daily_target)
    set_cell(ws, header_map, row, "Paid Amount", 0)
    set_cell(ws, header_map, row, "Remaining", amount)
    set_cell(ws, header_map, row, "Bill Status", "Pending")
    set_cell(ws, header_map, row, "Start Date", date_to_str(today))
    set_cell(ws, header_map, row, "Expected Clear Date", expected_clear)
    set_cell(ws, header_map, row, "Overdue Days", 0)
    set_cell(ws, header_map, row, "Stock Priority", "Medium")
    set_cell(ws, header_map, row, "Balance Limit", "")
    set_cell(ws, header_map, row, "Notes", entry.get("notes", ""))
    set_cell(ws, header_map, row, "Auto Payment Received", 0)
    set_cell(ws, header_map, row, "Last Payment Date", "")

    return row


# ==========================================
# VENDOR PAYMENT DISTRIBUTION
# ==========================================

def distribute_vendor_payment(
    vendor_df: pd.DataFrame,
    vendor_mask: pd.Series,
    payment_amount: float,
    bill_id: str = "",
) -> Tuple[pd.DataFrame, List[Dict[str, Any]], float]:
    """
    Returns:
      updated_df,
      allocations = list of {index, allocated}
      leftover_amount
    """
    updated_df = vendor_df.copy()
    allocations: List[Dict[str, Any]] = []
    remaining_payment = round(float(payment_amount), 2)
    payment_date = date_to_str(dt.date.today())

    if "Last Payment Date" in updated_df.columns:
        updated_df["Last Payment Date"] = updated_df["Last Payment Date"].apply(clean_text).astype("object")

    if remaining_payment <= 0:
        return updated_df, allocations, remaining_payment

    active = updated_df.loc[vendor_mask & (updated_df["Remaining"] > 0)].copy()
    bill_id = clean_text(bill_id)
    if bill_id and "Bill ID" in active.columns:
        active = active.loc[active["Bill ID"].astype(str).str.lower().eq(bill_id.lower())].copy()
    if active.empty:
        return updated_df, allocations, remaining_payment

    total_remaining = float(active["Remaining"].sum())
    if total_remaining <= 0:
        return updated_df, allocations, remaining_payment

    indices = active.index.tolist()
    for i, idx in enumerate(indices):
        row = updated_df.loc[idx]
        bill_remaining = float(row["Remaining"])
        if i == len(indices) - 1:
            alloc = min(bill_remaining, remaining_payment)
        else:
            alloc = min(bill_remaining, round(payment_amount * (bill_remaining / total_remaining), 2))
        alloc = round(max(min(alloc, remaining_payment), 0), 2)
        if alloc <= 0:
            continue
        updated_df.at[idx, "Paid Amount"] = round(float(row["Paid Amount"]) + alloc, 2)
        updated_df.at[idx, "Remaining"] = round(max(float(row["Bill Amount"]) - float(updated_df.at[idx, "Paid Amount"]), 0), 2)
        updated_df.at[idx, "Bill Status"] = "Paid" if float(updated_df.at[idx, "Remaining"]) <= 0 else "Pending"
        updated_df.at[idx, "Auto Payment Received"] = alloc
        updated_df.at[idx, "Last Payment Date"] = payment_date
        allocations.append(
            {
                "index": idx,
                "allocated": alloc,
                "bill_id": clean_text(row.get("Bill ID", "")),
            }
        )
        remaining_payment = round(remaining_payment - alloc, 2)

    return updated_df, allocations, remaining_payment


# ==========================================
# VENDOR RETURN DEDUCTION
# ==========================================

def apply_vendor_return(
    vendor_df: pd.DataFrame,
    vendor_mask: pd.Series,
    return_amount: float,
    product_hint: str = "",
    bill_id: str = "",
) -> Tuple[pd.DataFrame, float]:
    """
    Return amount reduces bill amount / remaining FIFO.
    It does NOT change cash. It reduces payable liability.
    """
    updated_df = vendor_df.copy()
    remaining_return = round(float(return_amount), 2)
    payment_date = date_to_str(dt.date.today())

    if "Last Payment Date" in updated_df.columns:
        updated_df["Last Payment Date"] = updated_df["Last Payment Date"].apply(clean_text).astype("object")

    if remaining_return <= 0:
        return updated_df, remaining_return

    active = updated_df.loc[vendor_mask & (updated_df["Remaining"] > 0)].copy()
    bill_id = clean_text(bill_id)
    if bill_id and "Bill ID" in active.columns:
        bill_match = active["Bill ID"].astype(str).str.lower().eq(bill_id.lower())
        if bill_match.any():
            active = active.loc[bill_match].copy()
    if active.empty:
        return updated_df, remaining_return

    if product_hint:
        hint = product_hint.lower()
        product_match = active["Product Name"].astype(str).str.lower().str.contains(hint, na=False)
        preferred = active.loc[product_match].copy()
        if not preferred.empty:
            active = preferred

    if "Date" in active.columns:
        active["_sort_date"] = pd.to_datetime(active["Date"], errors="coerce", dayfirst=True)
        active = active.sort_values(by=["_sort_date"], ascending=True)
    else:
        active = active.sort_index()

    for idx in active.index.tolist():
        if remaining_return <= 0:
            break

        row = updated_df.loc[idx]
        bill_amount = float(row["Bill Amount"])
        paid_amount = float(row["Paid Amount"])

        max_reducible = max(bill_amount - paid_amount, 0)
        deduction = min(max_reducible, remaining_return)
        deduction = round(max(deduction, 0), 2)

        if deduction <= 0:
            continue

        new_bill_amount = round(bill_amount - deduction, 2)
        new_remaining = round(max(new_bill_amount - paid_amount, 0), 2)

        updated_df.at[idx, "Bill Amount"] = new_bill_amount
        updated_df.at[idx, "Remaining"] = new_remaining
        updated_df.at[idx, "Bill Status"] = "Paid" if new_remaining <= 0 else "Pending"
        updated_df.at[idx, "Last Payment Date"] = payment_date

        remaining_return = round(remaining_return - deduction, 2)

    return updated_df, remaining_return


# ==========================================
# MAIN PROCESSOR
# ==========================================

def process_vendor_entries(
    entries: List[Dict[str, Any]],
    file_name: str = FILE_NAME,
    send_messages: bool = False,
) -> Dict[str, Any]:
    """
    Processes only Vendor entries from Daily_Entry-parsed items.
    Supported actions:
      - New Bill
      - Paid
      - Return
    """
    wb = load_workbook(file_name)
    ws_bills = wb[SHEET_VENDOR_BILLS]
    ws_logs = wb[SHEET_VENDOR_PAYMENTS]

    bills_header = get_header_map(ws_bills)
    logs_header = get_header_map(ws_logs)

    vendor_df = get_vendor_bills_df(file_name)

    vendor_entries = [
        e for e in entries
        if clean_text(e.get("type", "")) == "Vendor"
        and clean_text(e.get("action", "")) in {ACTION_NEW_BILL, ACTION_PAID, ACTION_RETURN}
    ]

    results = {
        "processed": 0,
        "vendors": [],
        "messages": [],
        "leftovers": [],
    }

    if not vendor_entries:
        save_workbook(wb, file_name)
        return results

    groups: Dict[Tuple[str, str], List[Dict[str, Any]]] = {}
    for e in vendor_entries:
        key = (
            clean_text(e.get("party_id", "")).upper(),
            clean_text(e.get("party_name", "")).lower(),
        )
        groups.setdefault(key, []).append(e)

    for (vendor_id, vendor_name_lc), group_entries in groups.items():
        display_name = clean_text(group_entries[0].get("party_name", "")) or vendor_name_lc.title()
        display_id = clean_text(group_entries[0].get("party_id", "")).upper()
        if not display_id:
            display_id = next_id_from_sheet(ws_bills, "Vendor ID", "V")
            for entry in group_entries:
                entry["party_id"] = display_id
        vendor_phone = lookup_vendor_phone(vendor_df, display_id, display_name)

        new_bill_entries = [e for e in group_entries if clean_text(e.get("action", "")) == ACTION_NEW_BILL]
        return_entries = [e for e in group_entries if clean_text(e.get("action", "")) == ACTION_RETURN]
        paid_entries = [e for e in group_entries if clean_text(e.get("action", "")) == ACTION_PAID]

        # 1) NEW BILLS
        for entry in new_bill_entries:
            bill_id = require_bill_id(entry)
            entry_phone = clean_text(entry.get("phone", ""))
            if entry_phone:
                vendor_phone = entry_phone
            ensure_vendor_master_record(wb, entry, phone=vendor_phone)
            row_num = add_vendor_bill(ws_bills, bills_header, entry, phone=vendor_phone)
            results["processed"] += 1

            new_row = {
                "Bill ID": bill_id,
                "Date": date_to_str(entry.get("date") or dt.date.today()),
                "Vendor ID": display_id,
                "Vendor Name": display_name,
                "Phone": vendor_phone,
                "Product Name": entry.get("product", ""),
                "Quantity": 1,
                "Bill Amount": round(to_number(entry.get("amount", 0)), 2),
                "Payment Type": "Cycle" if to_int(entry.get("cycle", 0)) > 0 else "Sale Based",
                "Payment Cycle Days": to_int(entry.get("cycle", 0)),
                "Daily Target": round(to_number(entry.get("amount", 0)) / max(to_int(entry.get("cycle", 0), 0), 1), 2) if to_int(entry.get("cycle", 0)) > 0 else 0,
                "Paid Amount": 0,
                "Remaining": round(to_number(entry.get("amount", 0)), 2),
                "Bill Status": "Pending",
                "Start Date": date_to_str(entry.get("date") or dt.date.today()),
                "Expected Clear Date": add_days(entry.get("date") or dt.date.today(), to_int(entry.get("cycle", 0))) if to_int(entry.get("cycle", 0)) > 0 else "",
                "Overdue Days": 0,
                "Stock Priority": "Medium",
                "Balance Limit": "",
                "Notes": entry.get("notes", ""),
                "Auto Payment Received": 0,
                "Last Payment Date": "",
            }
            vendor_df = pd.concat([vendor_df, pd.DataFrame([new_row])], ignore_index=True)

            append_payment_log(
                ws_logs,
                logs_header,
                entry.get("date") or dt.date.today(),
                display_id,
                display_name,
                round(to_number(entry.get("amount", 0)), 2),
                ACTION_NEW_BILL,
                bill_id=bill_id,
                payment_method=clean_text(entry.get("payment_method", "")),
                notes=f"New Bill | {entry.get('product', '')} | {entry.get('notes', '')}",
            )

        vendor_mask = normalize_vendor_match(vendor_df, display_id, display_name)

        # 2) RETURNS
        for entry in return_entries:
            bill_id = require_bill_id(entry)
            amount = round(to_number(entry.get("amount", 0)), 2)
            product_hint = clean_text(entry.get("product", ""))

            vendor_df, leftover = apply_vendor_return(
                vendor_df,
                vendor_mask,
                amount,
                product_hint=product_hint,
                bill_id=bill_id,
            )

            for idx in vendor_df.loc[vendor_mask].index:
                excel_row = idx + 2
                row_data = vendor_df.loc[idx]
                set_cell(ws_bills, bills_header, excel_row, "Bill Amount", round(to_number(row_data.get("Bill Amount", 0)), 2))
                set_cell(ws_bills, bills_header, excel_row, "Paid Amount", round(to_number(row_data.get("Paid Amount", 0)), 2))
                set_cell(ws_bills, bills_header, excel_row, "Remaining", round(to_number(row_data.get("Remaining", 0)), 2))
                set_cell(ws_bills, bills_header, excel_row, "Bill Status", row_data.get("Bill Status", "Pending"))
                set_cell(ws_bills, bills_header, excel_row, "Last Payment Date", row_data.get("Last Payment Date", ""))

            append_payment_log(
                ws_logs,
                logs_header,
                entry.get("date") or dt.date.today(),
                display_id,
                display_name,
                -amount,
                ACTION_RETURN,
                bill_id=bill_id,
                payment_method=clean_text(entry.get("payment_method", "")),
                notes=f"Return | {product_hint} | {entry.get('notes', '')}",
            )

            if leftover > 0:
                results["leftovers"].append(
                    {
                        "vendor": display_name,
                        "action": "Return",
                        "leftover": leftover,
                    }
                )

            results["processed"] += 1

        vendor_mask = normalize_vendor_match(vendor_df, display_id, display_name)

        # 3) PAYMENTS
        for entry in paid_entries:
            bill_id = optional_bill_id(entry)
            amount = round(to_number(entry.get("amount", 0)), 2)

            vendor_df, allocations, leftover = distribute_vendor_payment(
                vendor_df,
                vendor_mask,
                amount,
                bill_id=bill_id,
            )

            for idx in vendor_df.loc[vendor_mask].index:
                excel_row = idx + 2
                row_data = vendor_df.loc[idx]
                set_cell(ws_bills, bills_header, excel_row, "Paid Amount", round(to_number(row_data.get("Paid Amount", 0)), 2))
                set_cell(ws_bills, bills_header, excel_row, "Remaining", round(to_number(row_data.get("Remaining", 0)), 2))
                set_cell(ws_bills, bills_header, excel_row, "Bill Status", row_data.get("Bill Status", "Pending"))
                set_cell(ws_bills, bills_header, excel_row, "Auto Payment Received", round(to_number(row_data.get("Auto Payment Received", 0)), 2))
                set_cell(ws_bills, bills_header, excel_row, "Last Payment Date", row_data.get("Last Payment Date", ""))

            if allocations:
                for allocation in allocations:
                    allocated_bill_id = clean_text(allocation.get("bill_id", "")) or bill_id
                    append_payment_log(
                        ws_logs,
                        logs_header,
                        entry.get("date") or dt.date.today(),
                        display_id,
                        display_name,
                        round(to_number(allocation.get("allocated", 0)), 2),
                        ACTION_PAID,
                        bill_id=allocated_bill_id,
                        payment_method=clean_text(entry.get("payment_method", "")),
                        notes=payment_log_note("Paid", entry.get("notes", ""), allocated_bill_id if not bill_id else ""),
                    )
            else:
                append_payment_log(
                    ws_logs,
                    logs_header,
                    entry.get("date") or dt.date.today(),
                    display_id,
                    display_name,
                    amount,
                    ACTION_PAID,
                    bill_id=bill_id,
                    payment_method=clean_text(entry.get("payment_method", "")),
                    notes=payment_log_note("Paid", entry.get("notes", ""), bill_id),
                )

            if leftover > 0:
                results["leftovers"].append(
                    {
                        "vendor": display_name,
                        "action": "Paid",
                        "leftover": leftover,
                    }
                )

            results["processed"] += 1

        updated_vendor_rows = vendor_df.loc[vendor_mask].copy()

        if not updated_vendor_rows.empty:
            total_remaining = round(float(updated_vendor_rows["Remaining"].sum()), 2)
            total_paid = round(float(updated_vendor_rows["Paid Amount"].sum()), 2)
            total_bill = round(float(updated_vendor_rows["Bill Amount"].sum()), 2)

            cycle_rows = updated_vendor_rows[updated_vendor_rows["Payment Type"].astype(str).eq("Cycle")]
            total_target = round(float(cycle_rows["Daily Target"].sum()), 2)

            payment_ratio_percent = 100.0

            message = build_vendor_message(
                vendor_name=display_name,
                vendor_phone=vendor_phone,
                vendor_rows=updated_vendor_rows,
                suggested_payment=0,
                payment_ratio_percent=payment_ratio_percent,
                payment_date=dt.date.today(),
            )

            results["vendors"].append(
                {
                    "vendor_id": display_id,
                    "vendor_name": display_name,
                    "phone": vendor_phone,
                    "total_bill": total_bill,
                    "total_paid": total_paid,
                    "total_remaining": total_remaining,
                    "message": message,
                }
            )

            if send_messages and vendor_phone:
                sent = send_vendor_message(vendor_phone, display_name, message)
                if sent is False:
                    results["leftovers"].append(
                        {
                            "vendor": display_name,
                            "action": "WhatsApp",
                            "leftover": "Message not sent",
                        }
                    )

    save_workbook(wb, file_name)
    return results


# ==========================================
# STANDALONE TEST
# ==========================================

if __name__ == "__main__":
    from entry_processor import process_daily_entries

    data = process_daily_entries()
    result = process_vendor_entries(data["all_entries"], send_messages=False)

    print("vendor_engine ok ✅")
    print("Processed:", result["processed"])
    print("Vendors:", len(result["vendors"]))
