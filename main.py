from __future__ import annotations

import sys
import traceback
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

from openpyxl import load_workbook

from config import (
    ACTION_NEW_BILL,
    ACTION_PAID,
    ACTION_RETURN,
    DAILY_ENTRY_SHEET,
    FILE_NAME,
    MODE_MORNING,
    MODE_NIGHT,
    MODE_SINGLE,
    OWNER_NUMBER,
    TYPE_CUSTOMER,
    TYPE_VENDOR,
)
from customer_engine import (
    process_customer_entries,
    send_morning_customer_reminders,
    send_single_customer_message,
)
from entry_processor import clean_text, process_daily_entries
from ledger_engine import rebuild_ledgers
from summary_engine import generate_owner_summary, refresh_workbook_calculations
from vendor_engine import (
    process_vendor_entries,
    send_morning_vendor_reminders,
    send_single_vendor_message,
)
from whatsapp import send_owner_summary


BASE_DIR = Path(__file__).resolve().parent
FILE_PATH = BASE_DIR / FILE_NAME
VALID_ACTIONS = {ACTION_NEW_BILL, ACTION_PAID, ACTION_RETURN}


def parse_args(args: List[str]) -> Tuple[str, Optional[str], Optional[str]]:
    mode = MODE_NIGHT
    party_type: Optional[str] = None
    query: Optional[str] = None

    if args:
        mode = clean_text(args[0]).lower()

    if mode not in {MODE_NIGHT, MODE_MORNING, MODE_SINGLE}:
        raise ValueError("Use one mode only: night, morning, or single.")

    if mode == MODE_SINGLE:
        remaining = args[1:]
        if remaining and remaining[0].lower() in {"vendor", "customer"}:
            party_type = TYPE_VENDOR if remaining[0].lower() == "vendor" else TYPE_CUSTOMER
            remaining = remaining[1:]
        query = " ".join(remaining).strip() or None

    return mode, party_type, query


def infer_party_type(query: str) -> str:
    value = clean_text(query).upper()
    if value.startswith("C"):
        return TYPE_CUSTOMER
    return TYPE_VENDOR


def filter_entries_for_single(
    entries: Iterable[Dict[str, Any]],
    party_type: Optional[str],
    query: str,
) -> List[Dict[str, Any]]:
    q = clean_text(query).lower()
    filtered: List[Dict[str, Any]] = []

    for entry in entries:
        if party_type and clean_text(entry.get("type")) != party_type:
            continue

        party_id = clean_text(entry.get("party_id")).lower()
        party_name = clean_text(entry.get("party_name")).lower()
        if q in {party_id, party_name} or q in party_id or q in party_name:
            filtered.append(entry)

    return filtered


def mark_daily_entries_processed(
    entries: Iterable[Dict[str, Any]],
    file_name: Path = FILE_PATH,
) -> int:
    wb = load_workbook(file_name)
    ws = wb[DAILY_ENTRY_SHEET]

    headers = {
        clean_text(ws.cell(1, col).value): col
        for col in range(1, ws.max_column + 1)
    }
    processed_col = headers.get("Processed")
    if not processed_col:
        processed_col = ws.max_column + 1
        ws.cell(row=1, column=processed_col).value = "Processed"

    marked = 0
    for entry in entries:
        row_number = int(entry.get("row_number") or 0)
        action = clean_text(entry.get("action"))
        if row_number > 1 and action in VALID_ACTIONS:
            ws.cell(row=row_number, column=processed_col).value = "YES"
            marked += 1

    save_workbook(wb, file_name)
    return marked


def save_workbook(wb, file_name: Path) -> None:
    try:
        from workbook_ui import apply_workbook_ui
        apply_workbook_ui(wb)
        wb.save(file_name)
    except PermissionError as exc:
        raise PermissionError(
            "Excel file is open. Please close Shop_POS_Final_System.xlsx and run again."
        ) from exc


def send_summary(file_name: Path = FILE_PATH) -> Dict[str, Any]:
    summary_result = generate_owner_summary(file_name=str(file_name), update_dashboard=True)
    print("\nSending owner summary...")
    send_owner_summary(OWNER_NUMBER, summary_result["message"])
    return summary_result


def run_night() -> Dict[str, Any]:
    daily_data = process_daily_entries(file_name=str(FILE_PATH), only_unprocessed=True)
    entries = daily_data["all_entries"]

    vendor_result = process_vendor_entries(
        entries,
        file_name=str(FILE_PATH),
        send_messages=False,
    )
    customer_result = process_customer_entries(
        entries,
        file_name=str(FILE_PATH),
        send_messages=False,
    )
    refresh_workbook_calculations(file_name=str(FILE_PATH))
    ledger_result = rebuild_ledgers(file_name=str(FILE_PATH))
    summary_result = send_summary(FILE_PATH)
    marked = mark_daily_entries_processed(entries, FILE_PATH)

    return {
        "vendor_result": vendor_result,
        "customer_result": customer_result,
        "ledger_result": ledger_result,
        "summary_result": summary_result,
        "marked": marked,
    }


def run_morning() -> Dict[str, Any]:
    summary_result = refresh_workbook_calculations(file_name=str(FILE_PATH))
    available_cash = summary_result["available_cash"]

    vendor_result = send_morning_vendor_reminders(
        file_name=str(FILE_PATH),
        available_cash=available_cash,
        send_messages=True,
    )
    customer_result = send_morning_customer_reminders(
        file_name=str(FILE_PATH),
        send_messages=True,
    )
    ledger_result = rebuild_ledgers(file_name=str(FILE_PATH))

    print("\nSending owner summary...")
    send_owner_summary(OWNER_NUMBER, summary_result["message"])

    return {
        "vendor_result": vendor_result,
        "customer_result": customer_result,
        "ledger_result": ledger_result,
        "summary_result": summary_result,
        "marked": 0,
    }


def run_single(party_type: Optional[str], query: Optional[str]) -> Dict[str, Any]:
    if not query:
        raise ValueError("Single mode needs a party id or name.")

    party_type = party_type or infer_party_type(query)
    summary_result = refresh_workbook_calculations(file_name=str(FILE_PATH))
    if party_type == TYPE_VENDOR:
        vendor_result = send_single_vendor_message(
            query=query,
            file_name=str(FILE_PATH),
            available_cash=summary_result["available_cash"],
            send_messages=True,
        )
        customer_result = {"processed": 0, "customers": [], "messages": [], "leftovers": []}
    else:
        vendor_result = {"processed": 0, "vendors": [], "messages": [], "leftovers": []}
        customer_result = send_single_customer_message(
            query=query,
            file_name=str(FILE_PATH),
            send_messages=True,
        )
    ledger_result = rebuild_ledgers(file_name=str(FILE_PATH))

    return {
        "vendor_result": vendor_result,
        "customer_result": customer_result,
        "ledger_result": ledger_result,
        "summary_result": summary_result,
        "marked": 0,
    }


def print_result(mode: str, result: Dict[str, Any]) -> None:
    vendor_result = result["vendor_result"]
    customer_result = result["customer_result"]
    ledger_result = result["ledger_result"]

    print("\n==================================================")
    print("DONE")
    print("==================================================")
    print(f"Mode: {mode}")
    print(f"Vendor transactions/reminders: {vendor_result.get('processed', 0)}")
    print(f"Customer transactions/reminders: {customer_result.get('processed', 0)}")
    print(f"Daily rows marked processed: {result.get('marked', 0)}")
    print(f"Vendor ledger rows: {ledger_result['vendor_ledger_rows']}")
    print(f"Customer ledger rows: {ledger_result['customer_ledger_rows']}")

    for label, data in (("Vendor", vendor_result), ("Customer", customer_result)):
        leftovers = data.get("leftovers") or []
        if leftovers:
            print(f"\n{label} leftovers:")
            for item in leftovers:
                print(item)

    print("==================================================")


def main() -> None:
    mode, party_type, query = parse_args(sys.argv[1:])

    print("==================================================")
    print("SHOP POS SYSTEM")
    print("==================================================")
    print(f"Mode: {mode}")
    print(f"Excel: {FILE_PATH}")
    print("==================================================")

    if not FILE_PATH.exists():
        print(f"ERROR: Excel file not found at:\n{FILE_PATH}")
        sys.exit(1)

    try:
        if mode == MODE_MORNING:
            result = run_morning()
        elif mode == MODE_SINGLE:
            result = run_single(party_type, query)
        else:
            result = run_night()

        print_result(mode, result)

    except Exception as exc:
        print("\n==================================================")
        print("ERROR OCCURRED")
        print("==================================================")
        print(str(exc))
        print("\nFULL TRACEBACK:")
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()
