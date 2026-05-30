# customer_engine.py

from __future__ import annotations

import datetime as dt
import re
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
from openpyxl import load_workbook

from config import (
    FILE_NAME,
    SHEET_CUSTOMER_RECOVERY,
    SHEET_CUSTOMER_PAYMENTS,
    SHEET_CUSTOMER_MASTER,
    ACTION_NEW_BILL,
    ACTION_PAID,
    ACTION_RETURN,
)
from whatsapp import send_customer_message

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


def next_transaction_id(ws, prefix: str = "CP") -> str:
    return next_id_from_sheet(ws, "Transaction ID", prefix)


def require_bill_id(entry: Dict[str, Any]) -> str:
    bill_id = clean_text(entry.get("bill_id", ""))
    if not bill_id:
        row = entry.get("row_number", "")
        location = f" row {row}" if row else ""
        raise ValueError(f"Bill ID is required for Customer entry{location}.")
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


def normalize_customer_match(df: pd.DataFrame, customer_id: str, customer_name: str) -> pd.Series:
    customer_id = clean_text(customer_id).upper()
    customer_name = clean_text(customer_name).lower()

    party_id = df.get("Customer ID", pd.Series([""] * len(df))).astype(str).str.upper()
    party_name = df.get("Customer Name", pd.Series([""] * len(df))).astype(str).str.lower()

    mask = pd.Series([False] * len(df))
    if customer_id:
        mask = mask | (party_id == customer_id)
    if customer_name:
        mask = mask | (party_name == customer_name)

    return mask


def lookup_customer_phone(df: pd.DataFrame, customer_id: str, customer_name: str) -> str:
    if df.empty:
        return ""

    mask = normalize_customer_match(df, customer_id, customer_name)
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


def ensure_customer_master_record(wb, entry: Dict[str, Any], phone: str = "") -> None:
    if SHEET_CUSTOMER_MASTER not in wb.sheetnames:
        return
    ws = wb[SHEET_CUSTOMER_MASTER]
    headers = get_header_map(ws)
    customer_id = clean_text(entry.get("party_id")).upper()
    customer_name = clean_text(entry.get("party_name"))
    if not customer_id or not customer_name:
        return
    id_col = headers.get("Customer ID")
    existing_row = None
    if id_col:
        for row in range(2, ws.max_row + 1):
            if clean_text(ws.cell(row, id_col).value).upper() == customer_id:
                existing_row = row
                break
    row = existing_row or next_data_row(ws)
    set_cell(ws, headers, row, "Customer ID", customer_id)
    set_cell(ws, headers, row, "Customer Name", customer_name)
    set_cell(ws, headers, row, "Phone", phone or clean_text(entry.get("phone")))
    set_cell(ws, headers, row, "Area", clean_text(entry.get("area", "")))
    set_cell(ws, headers, row, "Address", clean_text(entry.get("address", "")))
    set_cell(ws, headers, row, "Notes", clean_text(entry.get("notes", "")))


def ensure_numeric_columns(df: pd.DataFrame) -> pd.DataFrame:
    numeric_cols = [
        "Bill Amount",
        "Paid",
        "Remaining",
        "Overdue Days",
    ]
    for col in numeric_cols:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
    return df


def get_customer_recovery_df(file_name: str = FILE_NAME) -> pd.DataFrame:
    df = pd.read_excel(file_name, sheet_name=SHEET_CUSTOMER_RECOVERY)
    df.columns = [clean_text(c) for c in df.columns]
    key_cols = [c for c in ["Bill ID", "Customer ID", "Customer Name"] if c in df.columns]
    if key_cols:
        df = df.dropna(how="all", subset=key_cols).copy()
    df = ensure_numeric_columns(df)
    return df


def append_payment_log(
    ws,
    header_map: Dict[str, int],
    date_value: Any,
    customer_id: str,
    customer_name: str,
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
    set_cell(ws, header_map, row, "Customer ID", customer_id)
    set_cell(ws, header_map, row, "Customer Name", customer_name)
    set_cell(ws, header_map, row, "Bill ID", bill_id)
    set_cell(ws, header_map, row, "Action", action)
    set_cell(ws, header_map, row, "Reference", bill_id)
    set_cell(ws, header_map, row, "Amount Paid", round(amount, 2))
    set_cell(ws, header_map, row, "Payment Method", payment_method)
    set_cell(ws, header_map, row, "Notes", notes)


def build_customer_message(
    customer_name: str,
    customer_phone: str,
    customer_rows: pd.DataFrame,
    payment_date: Optional[dt.date] = None,
) -> str:
    total_remaining = round(float(customer_rows["Remaining"].sum()), 2)
    total_bill = round(float(customer_rows["Bill Amount"].sum()), 2)
    total_paid = round(float(customer_rows["Paid"].sum()), 2)

    overdue_days = 0
    for _, row in customer_rows.iterrows():
        due_date = row.get("Due Date", None)
        due_date = to_date(due_date)
        if due_date:
            days = (dt.date.today() - due_date).days
            if days > overdue_days:
                overdue_days = days

    lines = []
    for _, row in customer_rows.iterrows():
        bill_id = clean_text(row.get("Bill ID", ""))
        bill_amount = int(to_number(row.get("Bill Amount", 0)))
        paid_amount = int(to_number(row.get("Paid", 0)))
        remaining = int(to_number(row.get("Remaining", 0)))
        area = clean_text(row.get("Area", ""))
        notes = clean_text(row.get("Notes", ""))

        lines.append(
            f"""Bill ID: {bill_id}
Bill Amount: {bill_amount}
Paid: {paid_amount}
Remaining: {remaining}"""
            + (f"\nArea: {area}" if area else "")
            + (f"\nNotes: {notes}" if notes else "")
        )

    payment_date_str = date_to_str(payment_date) if payment_date else ""

    return f"""Assalamualaikum {customer_name}

📊 ACCOUNT UPDATE

Total Bill:
{int(total_bill)}

Total Paid:
{int(total_paid)}

Total Pending Amount:
{int(total_remaining)}

Overdue Days:
{int(overdue_days)}

━━━━━━━━━━━━━━

{"\n━━━━━━━━━━━━━━\n".join(lines)}

📅 Update Date:
{payment_date_str}

Kindly clear your payment.

Thank you 🤝"""


def send_morning_customer_reminders(
    file_name: str = FILE_NAME,
    send_messages: bool = True,
) -> Dict[str, Any]:
    customer_df = get_customer_recovery_df(file_name)
    open_rows = customer_df[customer_df["Remaining"] > 0].copy()
    results = {
        "processed": 0,
        "customers": [],
        "messages": [],
        "leftovers": [],
    }

    if open_rows.empty:
        return results

    for (customer_id, customer_name), rows in open_rows.groupby(["Customer ID", "Customer Name"], dropna=False):
        display_id = clean_text(customer_id).upper()
        display_name = clean_text(customer_name)
        phone = lookup_customer_phone(customer_df, display_id, display_name)

        message = build_customer_message(
            customer_name=display_name,
            customer_phone=phone,
            customer_rows=rows,
            payment_date=dt.date.today(),
        )

        results["customers"].append(
            {
                "customer_id": display_id,
                "customer_name": display_name,
                "phone": phone,
                "total_remaining": round(float(rows["Remaining"].sum()), 2),
                "message": message,
            }
        )
        results["messages"].append(message)

        if send_messages and phone:
            sent = send_customer_message(phone, display_name, message)
            if sent is False:
                results["leftovers"].append(
                    {
                        "customer": display_name,
                        "action": "WhatsApp",
                        "leftover": "Message not sent",
                    }
                )

        results["processed"] += 1

    return results


def send_single_customer_message(
    query: str,
    file_name: str = FILE_NAME,
    send_messages: bool = True,
) -> Dict[str, Any]:
    customer_df = get_customer_recovery_df(file_name)
    q = clean_text(query).lower()
    result = {"processed": 0, "customers": [], "messages": [], "leftovers": []}
    if customer_df.empty or not q:
        return result

    mask = (
        customer_df.get("Customer ID", pd.Series(dtype=str)).astype(str).str.lower().str.contains(q, na=False)
        | customer_df.get("Customer Name", pd.Series(dtype=str)).astype(str).str.lower().str.contains(q, na=False)
        | customer_df.get("Bill ID", pd.Series(dtype=str)).astype(str).str.lower().str.contains(q, na=False)
    )
    rows = customer_df.loc[mask & (customer_df["Remaining"] > 0)].copy()
    if rows.empty:
        return result

    first = rows.iloc[0]
    display_id = clean_text(first.get("Customer ID", "")).upper()
    display_name = clean_text(first.get("Customer Name", ""))
    phone = lookup_customer_phone(customer_df, display_id, display_name)
    message = build_customer_message(display_name, phone, rows, payment_date=dt.date.today())
    result["customers"].append(
        {
            "customer_id": display_id,
            "customer_name": display_name,
            "phone": phone,
            "total_remaining": round(float(rows["Remaining"].sum()), 2),
            "message": message,
        }
    )
    result["messages"].append(message)
    if send_messages and phone:
        sent = send_customer_message(phone, display_name, message)
        if sent is False:
            result["leftovers"].append({"customer": display_name, "action": "WhatsApp", "leftover": "Message not sent"})
    result["processed"] = 1
    return result


def update_sheet_row_from_df(
    ws,
    header_map: Dict[str, int],
    row_num: int,
    df_row: pd.Series,
) -> None:
    for header, col in header_map.items():
        if header in df_row.index:
            ws.cell(row=row_num, column=col).value = df_row[header]


# ==========================================
# CUSTOMER NEW BILL
# ==========================================

def add_customer_bill(
    ws,
    header_map: Dict[str, int],
    entry: Dict[str, Any],
    phone: str = "",
) -> int:
    row = next_data_row(ws)
    today = entry.get("date") or dt.date.today()
    amount = round(to_number(entry.get("amount", 0)), 2)
    cycle = to_int(entry.get("cycle", 0), 0)

    customer_id = clean_text(entry.get("party_id", "")).upper()
    if not customer_id:
        customer_id = next_id_from_sheet(ws, "Customer ID", "C")
        entry["party_id"] = customer_id
    bill_id = require_bill_id(entry)

    due_date = add_days(today, cycle) if cycle > 0 else ""

    set_cell(ws, header_map, row, "Date", date_to_str(today))
    set_cell(ws, header_map, row, "Bill ID", bill_id)
    set_cell(ws, header_map, row, "Customer ID", customer_id)
    set_cell(ws, header_map, row, "Customer Name", entry.get("party_name", ""))
    set_cell(ws, header_map, row, "Phone", phone)
    set_cell(ws, header_map, row, "Area", entry.get("notes", ""))
    set_cell(ws, header_map, row, "Bill Amount", amount)
    set_cell(ws, header_map, row, "Paid", 0)
    set_cell(ws, header_map, row, "Remaining", amount)
    set_cell(ws, header_map, row, "Due Date", due_date)
    set_cell(ws, header_map, row, "Overdue Days", 0)
    set_cell(ws, header_map, row, "Status", "Pending")
    set_cell(ws, header_map, row, "Notes", entry.get("notes", ""))

    return row


# ==========================================
# CUSTOMER FIFO PAYMENT DISTRIBUTION
# ==========================================

def distribute_customer_payment(
    customer_df: pd.DataFrame,
    customer_mask: pd.Series,
    payment_amount: float,
    bill_id: str = "",
) -> Tuple[pd.DataFrame, List[Dict[str, Any]], float]:
    """
    FIFO payment distribution:
    oldest bill first.
    Returns:
      updated_df,
      allocations = list of {index, allocated},
      leftover_amount
    """
    updated_df = customer_df.copy()
    allocations: List[Dict[str, Any]] = []
    remaining_payment = round(float(payment_amount), 2)

    if remaining_payment <= 0:
        return updated_df, allocations, remaining_payment

    active = updated_df.loc[customer_mask & (updated_df["Remaining"] > 0)].copy()
    bill_id = clean_text(bill_id)
    if bill_id and "Bill ID" in active.columns:
        active = active.loc[active["Bill ID"].astype(str).str.lower().eq(bill_id.lower())].copy()
    if active.empty:
        return updated_df, allocations, remaining_payment

    # Oldest bills first
    if "Date" in active.columns:
        active["_sort_date"] = pd.to_datetime(active["Date"], errors="coerce", dayfirst=True)
        active = active.sort_values(by=["_sort_date"], ascending=True)
    else:
        active = active.sort_index()

    for idx in active.index.tolist():
        if remaining_payment <= 0:
            break

        row = updated_df.loc[idx]
        current_remaining = float(row["Remaining"])
        current_paid = float(row["Paid"])
        bill_amount = float(row["Bill Amount"])

        alloc = min(current_remaining, remaining_payment)
        alloc = round(max(alloc, 0), 2)

        if alloc <= 0:
            continue

        new_paid = round(current_paid + alloc, 2)
        new_remaining = round(max(bill_amount - new_paid, 0), 2)

        updated_df.at[idx, "Paid"] = new_paid
        updated_df.at[idx, "Remaining"] = new_remaining
        updated_df.at[idx, "Status"] = "Paid" if new_remaining <= 0 else "Pending"
        updated_df.at[idx, "Overdue Days"] = row.get("Overdue Days", 0)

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
# CUSTOMER RETURN DEDUCTION
# ==========================================

def apply_customer_return(
    customer_df: pd.DataFrame,
    customer_mask: pd.Series,
    return_amount: float,
    bill_id: str = "",
) -> Tuple[pd.DataFrame, float]:
    """
    Return amount reduces customer due FIFO.
    It reduces bill amount / remaining.
    """
    updated_df = customer_df.copy()
    remaining_return = round(float(return_amount), 2)

    if remaining_return <= 0:
        return updated_df, remaining_return

    active = updated_df.loc[customer_mask & (updated_df["Remaining"] > 0)].copy()
    bill_id = clean_text(bill_id)
    if bill_id and "Bill ID" in active.columns:
        active = active.loc[active["Bill ID"].astype(str).str.lower().eq(bill_id.lower())].copy()
    if active.empty:
        return updated_df, remaining_return

    # Oldest first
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
        paid_amount = float(row["Paid"])
        current_remaining = float(row["Remaining"])

        # Can only reduce unpaid portion
        max_reducible = max(bill_amount - paid_amount, 0)
        deduction = min(max_reducible, remaining_return)
        deduction = round(max(deduction, 0), 2)

        if deduction <= 0:
            continue

        new_bill_amount = round(bill_amount - deduction, 2)
        new_remaining = round(max(new_bill_amount - paid_amount, 0), 2)

        updated_df.at[idx, "Bill Amount"] = new_bill_amount
        updated_df.at[idx, "Remaining"] = new_remaining
        updated_df.at[idx, "Status"] = "Paid" if new_remaining <= 0 else "Pending"

        remaining_return = round(remaining_return - deduction, 2)

    return updated_df, remaining_return


# ==========================================
# MAIN PROCESSOR
# ==========================================

def process_customer_entries(
    entries: List[Dict[str, Any]],
    file_name: str = FILE_NAME,
    send_messages: bool = False,
) -> Dict[str, Any]:
    """
    Processes only Customer entries from Daily_Entry-parsed items.
    Supported actions:
      - New Bill
      - Paid
      - Return
    """
    wb = load_workbook(file_name)
    ws_recovery = wb[SHEET_CUSTOMER_RECOVERY]
    ws_logs = wb[SHEET_CUSTOMER_PAYMENTS]

    recovery_header = get_header_map(ws_recovery)
    logs_header = get_header_map(ws_logs)

    customer_df = get_customer_recovery_df(file_name)

    customer_entries = [
        e for e in entries
        if clean_text(e.get("type", "")) == "Customer"
        and clean_text(e.get("action", "")) in {ACTION_NEW_BILL, ACTION_PAID, ACTION_RETURN}
    ]

    results = {
        "processed": 0,
        "customers": [],
        "messages": [],
        "leftovers": [],
    }

    if not customer_entries:
        return results

    # Group by customer identity
    groups: Dict[Tuple[str, str], List[Dict[str, Any]]] = {}
    for e in customer_entries:
        key = (clean_text(e.get("party_id", "")).upper(), clean_text(e.get("party_name", "")).lower())
        groups.setdefault(key, []).append(e)

    for (customer_id, customer_name_lc), group_entries in groups.items():
        display_name = clean_text(group_entries[0].get("party_name", "")) or customer_name_lc.title()
        display_id = clean_text(group_entries[0].get("party_id", "")).upper()
        if not display_id:
            display_id = next_id_from_sheet(ws_recovery, "Customer ID", "C")
            for entry in group_entries:
                entry["party_id"] = display_id
        customer_phone = lookup_customer_phone(customer_df, display_id, display_name)

        new_bill_entries = [e for e in group_entries if clean_text(e.get("action", "")) == ACTION_NEW_BILL]
        return_entries = [e for e in group_entries if clean_text(e.get("action", "")) == ACTION_RETURN]
        paid_entries = [e for e in group_entries if clean_text(e.get("action", "")) == ACTION_PAID]

        # 1) NEW BILLS
        for entry in new_bill_entries:
            bill_id = require_bill_id(entry)
            entry_phone = clean_text(entry.get("phone", ""))
            if entry_phone:
                customer_phone = entry_phone
            ensure_customer_master_record(wb, entry, phone=customer_phone)
            row_num = add_customer_bill(ws_recovery, recovery_header, entry, phone=customer_phone)
            results["processed"] += 1

            new_row = {
                "Date": date_to_str(entry.get("date") or dt.date.today()),
                "Bill ID": bill_id,
                "Customer ID": entry.get("party_id", display_id),
                "Customer Name": display_name,
                "Phone": customer_phone,
                "Area": entry.get("notes", ""),
                "Bill Amount": round(to_number(entry.get("amount", 0)), 2),
                "Paid": 0,
                "Remaining": round(to_number(entry.get("amount", 0)), 2),
                "Due Date": add_days(entry.get("date") or dt.date.today(), to_int(entry.get("cycle", 0))) if to_int(entry.get("cycle", 0)) > 0 else "",
                "Overdue Days": 0,
                "Status": "Pending",
                "Notes": entry.get("notes", ""),
            }
            customer_df = pd.concat([customer_df, pd.DataFrame([new_row])], ignore_index=True)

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
                notes=f"New Bill | {entry.get('notes', '')}",
            )

        # Refresh mask after new bills
        customer_mask = normalize_customer_match(customer_df, display_id, display_name)

        # 2) RETURNS
        for entry in return_entries:
            bill_id = require_bill_id(entry)
            amount = round(to_number(entry.get("amount", 0)), 2)

            customer_df, leftover = apply_customer_return(
                customer_df,
                customer_mask,
                amount,
                bill_id=bill_id,
            )

            # Write back to workbook
            for idx in customer_df.loc[customer_mask].index:
                excel_row = idx + 2
                row_data = customer_df.loc[idx]
                set_cell(ws_recovery, recovery_header, excel_row, "Bill Amount", round(to_number(row_data.get("Bill Amount", 0)), 2))
                set_cell(ws_recovery, recovery_header, excel_row, "Paid", round(to_number(row_data.get("Paid", 0)), 2))
                set_cell(ws_recovery, recovery_header, excel_row, "Remaining", round(to_number(row_data.get("Remaining", 0)), 2))
                set_cell(ws_recovery, recovery_header, excel_row, "Status", row_data.get("Status", "Pending"))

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
                notes=f"Return | {entry.get('notes', '')}",
            )

            if leftover > 0:
                results["leftovers"].append(
                    {
                        "customer": display_name,
                        "action": "Return",
                        "leftover": leftover,
                    }
                )

            results["processed"] += 1

        # Refresh mask again after returns
        customer_mask = normalize_customer_match(customer_df, display_id, display_name)

        # 3) PAYMENTS (FIFO)
        for entry in paid_entries:
            bill_id = optional_bill_id(entry)
            amount = round(to_number(entry.get("amount", 0)), 2)

            customer_df, allocations, leftover = distribute_customer_payment(
                customer_df,
                customer_mask,
                amount,
                bill_id=bill_id,
            )

            # Write back to workbook
            for idx in customer_df.loc[customer_mask].index:
                excel_row = idx + 2
                row_data = customer_df.loc[idx]
                set_cell(ws_recovery, recovery_header, excel_row, "Bill Amount", round(to_number(row_data.get("Bill Amount", 0)), 2))
                set_cell(ws_recovery, recovery_header, excel_row, "Paid", round(to_number(row_data.get("Paid", 0)), 2))
                set_cell(ws_recovery, recovery_header, excel_row, "Remaining", round(to_number(row_data.get("Remaining", 0)), 2))
                set_cell(ws_recovery, recovery_header, excel_row, "Status", row_data.get("Status", "Pending"))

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
                        "customer": display_name,
                        "action": "Paid",
                        "leftover": leftover,
                    }
                )

            results["processed"] += 1

        # Build updated message
        updated_customer_rows = customer_df.loc[customer_mask].copy()

        if not updated_customer_rows.empty:
            message = build_customer_message(
                customer_name=display_name,
                customer_phone=customer_phone,
                customer_rows=updated_customer_rows,
                payment_date=dt.date.today(),
            )

            total_remaining = round(float(updated_customer_rows["Remaining"].sum()), 2)
            total_bill = round(float(updated_customer_rows["Bill Amount"].sum()), 2)
            total_paid = round(float(updated_customer_rows["Paid"].sum()), 2)

            results["customers"].append(
                {
                    "customer_id": display_id,
                    "customer_name": display_name,
                    "phone": customer_phone,
                    "total_bill": total_bill,
                    "total_paid": total_paid,
                    "total_remaining": total_remaining,
                    "message": message,
                }
            )

            if send_messages and customer_phone:
                sent = send_customer_message(customer_phone, display_name, message)
                if sent is False:
                    results["leftovers"].append(
                        {
                            "customer": display_name,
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
    result = process_customer_entries(data["all_entries"], send_messages=False)

    print("customer_engine ok ✅")
    print("Processed:", result["processed"])
    print("Customers:", len(result["customers"]))
