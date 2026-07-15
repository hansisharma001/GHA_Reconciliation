"""
╔══════════════════════════════════════════════════════════════════════════════╗
║          BUSINESS CONFIGURATION BOARD  —  EDIT THIS FILE TO CONFIGURE       ║
╚══════════════════════════════════════════════════════════════════════════════╝
All run-time parameters live here. No other file needs to be touched for
normal operations.
"""
from pathlib import Path
 
# ─────────────────────────────────────────────────────────────────────────────
# MASTER SWITCHES
# ─────────────────────────────────────────────────────────────────────────────
# Set True  → runs entirely on local rule-based automation (no Outlook, no cloud)
# Set False → enables Outlook attachment fetching
MANUAL_OVERRIDE = True
 
# ─────────────────────────────────────────────────────────────────────────────
# TARGET PERIOD
# ─────────────────────────────────────────────────────────────────────────────
TARGET_MONTH: int = 5        # 1-12
TARGET_YEAR:  int = 2026
 
# ─────────────────────────────────────────────────────────────────────────────
# DIRECTORY PATHS  (relative to project root; can be overridden with absolute paths)
# ─────────────────────────────────────────────────────────────────────────────
BASE_DIR    = Path(__file__).parent
INPUT_DIR   = BASE_DIR / "data" / "input"          # Manual file drop zone
MASTER_DIR  = BASE_DIR / "data" / "master"         # Monthly accumulation files
OUTPUT_DIR  = BASE_DIR / "data" / "output"         # Final reconciliation reports
LOG_DIR     = BASE_DIR / "logs"
 
# ─────────────────────────────────────────────────────────────────────────────
# OUTLOOK SETTINGS  (only used when MANUAL_OVERRIDE = False)
# ─────────────────────────────────────────────────────────────────────────────
# Outlook folder index: 6 = Inbox
OUTLOOK_FOLDER_INDEX: int = 6
# Staging directory where Outlook attachments are saved before processing
OUTLOOK_STAGING_DIR = INPUT_DIR / "outlook_staging"
 
# ─────────────────────────────────────────────────────────────────────────────
# FILE CLASSIFICATION PATTERNS  (case-insensitive regex)
# ─────────────────────────────────────────────────────────────────────────────
# A file is classified as DSR if its stem matches any of these tokens
DSR_NAME_PATTERN:  str = r"(dsr|sales|ebt|daily|report)"
# A file is classified as NAV/PBC if its stem matches
NAV_NAME_PATTERN:  str = r"(pbc|payment.*batch|navitaire)"
 
# Schema fingerprint fallback — minimum columns that must be present
DSR_REQUIRED_COLS: list = ["PNR"]
NAV_REQUIRED_COLS: list = ["PNR"]
 
# ─────────────────────────────────────────────────────────────────────────────
# DSR COLUMN NAMES  (exact names as they appear in the DSR Excel)
# ─────────────────────────────────────────────────────────────────────────────
DSR_PNR_COL:         str = "PNR"
DSR_LOCATION_COL:    str = "Location"
DSR_FLIGHT_DATE_COL: str = "Flight Date"
DSR_FOP_COL:         str = "FOP"
DSR_CASH_COL:        str = "Cash Amount"
DSR_CREDIT_COL:      str = "Credit Card Amount"
DSR_CURRENCY_COL:    str = "Currency"
DSR_TOTAL_COL:       str = "TOTAL Amount(Cash + Credit Amount)"
 
# ─────────────────────────────────────────────────────────────────────────────
# NAVITAIRE / PBC COLUMN NAMES  (exact names as they appear in PBC Excel)
# ─────────────────────────────────────────────────────────────────────────────
NAV_PNR_COL:         str = "PNR"
NAV_AMOUNT_COL:      str = "PaymentAmount"   # adjust if column name differs
NAV_CURRENCY_COL:    str = "CurrencyCode"
 
# ─────────────────────────────────────────────────────────────────────────────
# MATCHING PARAMETERS
# ─────────────────────────────────────────────────────────────────────────────
# difflib similarity cutoff for fuzzy PNR matching (0.0–1.0)
FUZZY_MATCH_CUTOFF: float = 0.75
# Value in FOP column that identifies Cash payments
CASH_FOP_VALUE:     str   = "CA"
 
# ─────────────────────────────────────────────────────────────────────────────
# OUTPUT / MASTER FILE NAMING
# ─────────────────────────────────────────────────────────────────────────────
# {month} = 3-letter month abbreviation, {year} = 4-digit year
MASTER_FILE_TEMPLATE: str = "DSR_ALL_{month}{year}.xlsx"
 
# Excel output sheet names
MAPPING_SHEET:  str = "DSR_Mapping"
SUMMARY_SHEET:  str = "Detailed Summary"
 
# ─────────────────────────────────────────────────────────────────────────────
# EXCEL STYLING
# ─────────────────────────────────────────────────────────────────────────────
# Header row fill colors (hex, no leading #)
HEADER_FILL_COLOR:   str = "404040"   # Dark grey
HEADER_FONT_COLOR:   str = "FFFFFF"   # White
COL_E_FILL_COLOR:    str = "FFF2CC"   # Amber highlight for NAV Cash column
SUB_HEADER_FILL:     str = "D9D9D9"   # Light grey for sub-headers
 
# Number format for all financial columns
FINANCIAL_FORMAT: str = '#,##0.00'

# ─────────────────────────────────────────────────────────────────────────────
# CURRENCY TOLERANCE EXCEPTION
# ─────────────────────────────────────────────────────────────────────────────
CURRENCY_TOLERANCE = {
    "AED": 4,
    "BDT": 150,
    "BHD": 0,
    "CNY": 7,
    "EUR": 1,
    "GBP": 1,
    "HKD": 8,
    "IDR": 20000,
    "INR": 100,
    "KES": 150,
    "KHR": 4000,
    "LKR": 400,
    "MUR": 50,
    "MYR": 4,
    "NPR": 200,
    "OMR": 0,
    "QAR": 4,
    "SAR": 4,
    "SCR": 20,
    "SGD": 1,
    "THB": 40,
    "TRY": 50,
    "USD": 1
}

# ─────────────────────────────────────────────────────────────────────────────
# FOP MAPPING
# ─────────────────────────────────────────────────────────────────────────────
NAV_ALLOWED_FOP = {
 
    "BKK": ["CA","EI","ED","EM","EN","EV","EA"],
    "DXB": ["CA","EI","ED","EM","EN","EV","EA"],
    "KTM": ["CA","EI","ED","EM","EN","EV","EA"],
    "MCT": ["CA","EI","ED","EM","EN","EV","EA"],
    "SIN": ["CA","EI","ED","EM","EN","EV","EA"],
    "SHJ": ["CA","EI","ED","EM","EN","EV","EA"],
    "DOH": ["CA","EI","ED","EM","EN","EV","EA"],
    "CMB": ["CA","EI","ED","EM","EN","EV","EA"],
    "AUH": ["CA","EI","ED","EM","EN","EV","EA"],
    "KWI": ["CA","EI","ED","EM","EN","EV","EA"],
    "HKG": ["CA","EI","ED","EM","EN","EV","EA"],
    "MLE": ["CA","EI","ED","EM","EN","EV","EA"],
    "KUL": ["CA","EI","ED","EM","EN","EV","EA"],
    "IST": ["CA","EI","ED","EM","EN","EV","EA"],
    "JED": ["CA","EI","ED","EM","EN","EV","EA"],
    "DMM": ["CA","EI","ED","EM","EN","EV","EA"],
    "RUH": ["CA","EI","ED","EM","EN","EV","EA"],
    "HAN": ["CA","EI","ED","EM","EN","EV","EA"],
    "SGN": ["CA","EI","ED","EM","EN","EV","EA"],
    "DAC": ["CA","EI","ED","EM","EN","EV","EA"],
    "BAH": ["CA","EI","ED","EM","EN","EV","EA"],
    "RKT": ["CA","EI","ED","EM","EN","EV","EA"],
    "CGK": ["CA","EI","ED","EM","EN","EV","EA"],
    "NBO": ["CA","EI","ED","EM","EN","EV","EA"],
    "TBS": ["CA","EI","ED","EM","EN","EV","EA"],
    "TAS": ["CA","EI","ED","EM","EN","EV","EA"],
    "GYD": ["CA","EI","ED","EM","EN","EV","EA"],
    "ALA": ["CA","EI","ED","EM","EN","EV","EA"],
    "DPS": ["CA","EI","ED","EM","EN","EV","EA"],
    "JAF": ["CA","EI","ED","EM","EN","EV","EA"],
    "MRU": ["CA","EI","ED","EM","EN","EV","EA"],
    "LGK": ["CA","EI","ED","EM","EN","EV","EA"],
    "PEN": ["CA","EI","ED","EM","EN","EV","EA"],
    "MED": ["CA","EI","ED","EM","EN","EV","EA"],
    "FJR": ["CA","EI","ED","EM","EN","EV","EA"],
    "SEZ": ["CA","EI","ED","EM","EN","EV","EA"],
    "AMS": ["CA","EI","ED","EM","EN","EV","EA"],
    "MAN": ["CA","EI","ED","EM","EN","EV","EA"],
    "CAN": ["CA","EI","ED","EM","EN","EV","EA"],
    "LHR": ["CA","EI","ED","EM","EN","EV","EA"],
    "CPH": ["CA","EI","ED","EM","EN","EV","EA"],
    "SAI": ["CA","EI","ED","EM","EN","EV","EA"],
    "ATH": ["CA","EI","ED","EM","EN","EV","EA"],
    "PVG": ["CA","EI","ED","EM","EN","EV","EA"],
    "RUN": ["CA","EI","ED","EM","EN","EV","EA"],
    "XMN": ["CA","EI","ED","EM","EN","EV","EA"],
 
    # CA only
    "HKT": ["CA"],
    "KBV": ["CA"]
}