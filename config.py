# config.py

# ==========================================
# FILE SETTINGS
# ==========================================

FILE_NAME = "Shop_POS_Final_System.xlsx"

# Excel sheet names
DAILY_ENTRY_SHEET = "Daily_Entry"
SHEET_VENDOR_BILLS = "Vendor_Bills"
SHEET_VENDOR_PAYMENTS = "Vendor_Payments"
SHEET_CUSTOMER_RECOVERY = "Customer_Recovery"
SHEET_CUSTOMER_PAYMENTS = "Customer_Payments"
SHEET_VENDOR_MASTER = "Vendor_Master"
SHEET_CUSTOMER_MASTER = "Customer_Master"
SHEET_CASH_CONTROL = "Cash_Control"
SHEET_LEDGERS_VENDOR = "Vendor_Ledger"
SHEET_LEDGERS_CUSTOMER = "Customer_Ledger"
SHEET_DASHBOARD = "Dashboard"
SHEET_CONTROL = "Control"
SHEET_LISTS = "Lists"

# ==========================================
# WHATSAPP SETTINGS
# ==========================================

OWNER_NUMBER = "+923487462941"
WHATSAPP_DELAY_SECONDS = 20
WHATSAPP_POST_CLICK_DELAY = 2
WHATSAPP_POST_ENTER_DELAY = 5

# ==========================================
# RUN MODES
# ==========================================

MODE_NIGHT = "night"
MODE_MORNING = "morning"
MODE_SINGLE = "single"

# ==========================================
# PARTY TYPES
# ==========================================

TYPE_VENDOR = "Vendor"
TYPE_CUSTOMER = "Customer"

# ==========================================
# ACTION TYPES
# ==========================================

ACTION_NEW_BILL = "New Bill"
ACTION_PAID = "Paid"
ACTION_RETURN = "Return"

# ==========================================
# VENDOR BILL RULES
# ==========================================

PAYMENT_TYPE_CYCLE = "Cycle"
PAYMENT_TYPE_SALE_BASED = "Sale Based"

PAYMENT_TYPES_ALLOWED = [
    PAYMENT_TYPE_CYCLE,
    PAYMENT_TYPE_SALE_BASED,
]

# ==========================================
# BASIC LISTS FOR VALIDATION
# ==========================================

PARTY_TYPES_ALLOWED = [
    TYPE_VENDOR,
    TYPE_CUSTOMER,
]

ACTIONS_ALLOWED = [
    ACTION_NEW_BILL,
    ACTION_PAID,
    ACTION_RETURN,
]

PRIORITY_LEVELS_ALLOWED = [
    "High",
    "Medium",
    "Low",
]

STOCK_PRIORITY_ALLOWED = [
    "High",
    "Medium",
    "Low",
]

BILL_STATUS_ALLOWED = [
    "Pending",
    "Paid",
]

# ==========================================
# DEFAULT BEHAVIOR
# ==========================================

DEFAULT_CYCLE_DAYS = 0
DEFAULT_AMOUNT = 0
DEFAULT_TEXT = ""
DEFAULT_DATE_FORMAT = "%d-%m-%Y"

# ==========================================
# WHATSAPP TIMING
# ==========================================

DEFAULT_MESSAGE_OFFSET_MINUTES = 2

# ==========================================
# DEBUG
# ==========================================

DEBUG = True
