# entry_processor.py

from __future__ import annotations

import datetime as dt
from typing import Any, Dict, List, Optional

import pandas as pd

from config import (
    FILE_NAME,
    DAILY_ENTRY_SHEET,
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


def to_int(value: Any, default: int = 0) -> int:

    try:
        return int(round(to_number(value, default), 0))

    except Exception:
        return default


def to_date(value: Any) -> Optional[dt.date]:

    if pd.isna(value):
        return None

    text = str(value).strip()

    try:

        if "-" in text and len(text.split("-")[0]) <= 2:

            parsed = pd.to_datetime(
                text,
                format="%d-%m-%Y",
                errors="coerce"
            )

        else:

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


def load_master_lookup(file_name: str, sheet_name: str, id_column: str) -> Dict[str, Dict[str, Any]]:
    try:
        df = pd.read_excel(file_name, sheet_name=sheet_name)
    except Exception:
        return {}
    df.columns = [clean_text(col) for col in df.columns]
    lookup: Dict[str, Dict[str, Any]] = {}
    if id_column not in df.columns:
        return lookup
    for _, row in df.iterrows():
        party_id = clean_text(row.get(id_column)).upper()
        if party_id:
            lookup[party_id] = row.to_dict()
    return lookup


def enrich_from_master(entry: Dict[str, Any], vendor_master: Dict[str, Dict[str, Any]], customer_master: Dict[str, Dict[str, Any]]) -> Dict[str, Any]:
    party_type = clean_text(entry.get("type"))
    party_id = clean_text(entry.get("party_id")).upper()
    if not party_id:
        return entry

    master = vendor_master.get(party_id) if party_type == "Vendor" else customer_master.get(party_id) if party_type == "Customer" else None
    if not master:
        if not clean_text(entry.get("party_name")):
            raise ValueError(f"{party_type} ID {party_id} not found in master data. Enter party name/phone once to create it safely.")
        return entry

    if party_type == "Vendor":
        entry["party_name"] = clean_text(entry.get("party_name")) or clean_text(master.get("Vendor Name"))
        entry["phone"] = clean_text(entry.get("phone")) or clean_text(master.get("Phone"))
        entry["notes"] = clean_text(entry.get("notes")) or clean_text(master.get("Notes"))
        if not entry.get("cycle"):
            entry["cycle"] = to_int(master.get("Default Cycle"), 0)
        entry["visit_type"] = clean_text(master.get("Visit Type"))
        entry["visit_days"] = clean_text(master.get("Visit Days"))
        entry["visit_frequency"] = clean_text(master.get("Visit Frequency"))
        entry["priority"] = clean_text(master.get("Priority"))
    elif party_type == "Customer":
        entry["party_name"] = clean_text(entry.get("party_name")) or clean_text(master.get("Customer Name"))
        entry["phone"] = clean_text(entry.get("phone")) or clean_text(master.get("Phone"))
        entry["notes"] = clean_text(entry.get("notes")) or clean_text(master.get("Notes"))
        entry["area"] = clean_text(master.get("Area"))
        entry["address"] = clean_text(master.get("Address"))
    return entry


# ==========================================
# PARSE SINGLE ROW
# ==========================================

def parse_daily_entry_row(
    row,
    row_number: int = 0
) -> Dict[str, Any]:
    product = clean_text(
        row.get("Product", row.get("Product Name", ""))
    )

    parsed = {

        "row_number": row_number,

        "date": to_date(
            row.get("Date")
        ),

        "type": clean_text(
            row.get("Type")
        ),

        "action": clean_text(
            row.get("Action")
        ),

        "party_id": clean_text(
            row.get("Party ID")
        ),

        "party_name": clean_text(
            row.get("Party Name")
        ),

        "phone": clean_text(
            row.get("Phone")
        ),

        "bill_id": clean_text(
            row.get("Bill ID", row.get("Invoice Number", ""))
        ),

        "product": product,

        "product_name": product,

        "amount": to_number(
            row.get("Amount")
        ),

        "cycle": to_int(
            row.get("Cycle")
        ),

        "payment_type": clean_text(
            row.get("Payment Type")
        ),

        "payment_method": clean_text(
            row.get("Payment Method")
        ),

        "notes": clean_text(
            row.get("Notes")
        ),

        "processed": clean_text(
            row.get("Processed")
        ).upper(),
    }

    return parsed


# ==========================================
# PARSE DAILY ENTRIES
# ==========================================

def parse_daily_entries(
    file_name: str = FILE_NAME,
    sheet_name: str = DAILY_ENTRY_SHEET,
    only_unprocessed: bool = True,
) -> List[Dict[str, Any]]:

    df = pd.read_excel(
        file_name,
        sheet_name=sheet_name
    )

    df.columns = [
        clean_text(col)
        for col in df.columns
    ]

    entries = []
    vendor_master = load_master_lookup(file_name, SHEET_VENDOR_MASTER, "Vendor ID")
    customer_master = load_master_lookup(file_name, SHEET_CUSTOMER_MASTER, "Customer ID")

    for idx, row in df.iterrows():

        key_values = [
            row.get("Date"),
            row.get("Type"),
            row.get("Party ID"),
            row.get("Party Name"),
            row.get("Action"),
            row.get("Amount"),
        ]
        if all(clean_text(value) == "" for value in key_values):
            continue

        processed_value = clean_text(
            row.get("Processed", "")
        ).upper()

        if only_unprocessed and processed_value == "YES":
            continue

        parsed = parse_daily_entry_row(
            row,
            row_number=idx + 2
        )
        parsed = enrich_from_master(parsed, vendor_master, customer_master)

        entries.append(parsed)

    return entries


# ==========================================
# SUMMARY
# ==========================================

def build_summary(entries: List[Dict[str, Any]]) -> Dict[str, Any]:

    summary = {

        "total_entries": len(entries),

        "vendors": 0,
        "customers": 0,

        "vendor_amount": 0,
        "customer_amount": 0,
    }

    for entry in entries:

        entry_type = clean_text(
            entry.get("type", "")
        ).lower()

        amount = to_number(
            entry.get("amount", 0)
        )

        if entry_type == "vendor":

            summary["vendors"] += 1
            summary["vendor_amount"] += amount

        elif entry_type == "customer":

            summary["customers"] += 1
            summary["customer_amount"] += amount

    return summary


# ==========================================
# MAIN PROCESS
# ==========================================

def process_daily_entries(
    file_name: str = FILE_NAME,
    only_unprocessed: bool = True,
) -> Dict[str, Any]:

    entries = parse_daily_entries(
        file_name=file_name,
        sheet_name=DAILY_ENTRY_SHEET,
        only_unprocessed=only_unprocessed,
    )

    summary = build_summary(entries)

    return {

        "all_entries": entries,
        "summary": summary,
    }


# ==========================================
# STANDALONE TEST
# ==========================================

if __name__ == "__main__":

    result = process_daily_entries()

    print("entry_processor ok ✅")

    print(
        f"Total entries: {result['summary']['total_entries']}"
    )

    print(
        f"Vendor entries: {result['summary']['vendors']}"
    )

    print(
        f"Customer entries: {result['summary']['customers']}"
    )
