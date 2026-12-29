"""
Brand-Model Cleaner
===================
Cleans the daily/current sales export (a MODEL column is used when present, otherwise MODEL is derived from LONG_DESCRIPTION) and
writes a TRIMMED workbook: only the columns listed in OUTPUT_COLUMNS, with brands, models and stores standardized.
It replaces the Current/Daily Sales Cleaner and brings together the cleaning rules of the other cleaners:

    Allocation Warehouse removal ........ Database / Brand Performance / Cadence / Meta Ads cleaners
    Store Credit removal ................ Existing DB cleaner (see REMOVE_STORE_CREDITS)
    Store masking + standard store names . Database (name map), Brand Performance (RAP -> RAPTOR), Cadence (typo fixes)
    Customer-name fuzzy matching ......... all cleaners
    Brand masking ........................ Jinko / Akaso / Plaud / ZZ rules, plus one spelling per brand
    Interest lines ....................... Database + Existing DB cleaners (added to the largest sale line, audited;
                                            the brand "UG Interest Amount" is ignored)
    Sale/return pair offsetting .......... all cleaners (audited with a PAIR_ID)
    Accessory roll-up .................... Database cleaner (same brand only here, see ROLLUP_SAME_BRAND_ONLY)
    Zero-price removal ................... all cleaners
    Unit type ............................ Main Unit / Accessory / N/A per line (see classify_unit_type)
    Product tag .......................... Cadence cleaner's PRODUCT_TAG (Raptor / EcoFlow / Insta360 / Oura lines; blank for other brands)
    Negative store-day removal ........... Brand Performance cleaner (OFF by default, see REMOVE_NEGATIVE_STORE_DAYS)

Every removed row is written to the "Removal Audit Log" sheet; every brand/store rename is summarised in the
"Masking Summary" sheet.
"""
from __future__ import annotations

import datetime
import difflib
import math
import os
import re
from itertools import combinations
from pathlib import Path
from typing import Any, Optional

import numpy as np
import pandas as pd
import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

# =========================================================
# CONFIG & MAPPINGS
# =========================================================

# The app can point this elsewhere through the STRAT_OUTPUT_DIR environment variable.
OUTPUT_DIR = Path(os.environ.get("STRAT_OUTPUT_DIR") or (Path.home() / "Desktop" / "Cleaned Data"))

HEADER_SCAN_ROWS = 30
MIN_HEADER_MATCHES = 5

EXPECTED_COLUMNS = [
    "DATABASE_NAME", "STORE_CODE", "STORE_NAME", "RCPT_DATE", "RECEIPT_NO",
    "CUSTOMER_NAME", "MOBILE_NUMBER", "ADDRESS_1", "TRANSACTION_TYPE", "SERIAL_NO",
    "DESCRIPTION_1", "BRAND", "MODEL", "LONG_DESCRIPTION", "SOLD_QTY", "TENDER_TYPE",
    "CARD_TYPE", "TYPE_OF_PAYMENT", "TERMS", "AUTHORIZATION_CODE", "USE_CASE", "TAG",
    "ASSOCIATE", "UNIT_ORIG_PRICE_W_TAX", "UNIT_DISC_AMT_W_TAX",
    "UNIT_FINAL_PRICE_W_TAX", "EXT_PRICE_W_TAX", "GENERAL_NOTES",
]

COLUMN_ALIASES = {"UNIT_ORGI_PRICE_W_TAX": "UNIT_ORIG_PRICE_W_TAX"}

# MODEL is OPTIONAL: when the export has it, it is used as exported (then MODEL_OVERRIDES); when it does not, MODEL is
# derived from LONG_DESCRIPTION (see derive_model).
# The columns the cleaner cannot run without (the app enables the button only when a file has all of them).
REQUIRED_COLUMNS = ["STORE_NAME", "RCPT_DATE", "SOLD_QTY", "EXT_PRICE_W_TAX", "BRAND", "LONG_DESCRIPTION"]

# Dropped as soon as the file is read (never needed, and they keep the Removal Audit Log readable).
COLUMNS_TO_REMOVE = [
    "DATABASE_NAME", "MOBILE_NUMBER", "SERIAL_NO", "CARD_TYPE", "AUTHORIZATION_CODE",
    "USE_CASE", "UNIT_ORIG_PRICE_W_TAX", "UNIT_DISC_AMT_W_TAX", "UNIT_FINAL_PRICE_W_TAX",
    "TERMS", "TYPE_OF_PAYMENT",
]

# THE TRIMMED OUTPUT: the main sheet holds only these columns, in this order (a column the file lacks is skipped).
# Date columns by mode -- Regular: MONTH_NAME, MONTH_NO, WEEK_NO, QUARTER_YEAR. MoM: DATE_RANGE, MONTH_NO.
# WoW: WEEK_NO only. (The ones a mode does not use are never created, so they are skipped here.)
# STORE_CODE, ADDRESS_1, DESCRIPTION_1 and TENDER_TYPE are still used while cleaning (pairing, interest matching) and
# stay visible in the Removal Audit Log, but are left out of the cleaned sheet. CUSTOMER_NAME and GENERAL_NOTES are listed
# below, so they ARE kept.
OUTPUT_COLUMNS = [
    "CHANNEL", "STORE_NAME", "STORE_TYPE", "SALES_DIVISION", "CUSTOMER_NAME", "RCPT_DATE", "DATE_RANGE", "MONTH_NAME", "MONTH_NO", "WEEK_NO", "QUARTER_YEAR",
    "RECEIPT_NO", "TRANSACTION_TYPE", "BRAND", "MODEL", "LONG_DESCRIPTION", "UNIT_TYPE", "PRODUCT_TAG",
    "SOLD_QTY", "TAG", "ASSOCIATE", "EXT_PRICE_W_TAX","GENERAL_NOTES",
]

TEXT_ID_COLUMNS = ["STORE_CODE", "RECEIPT_NO", "DESCRIPTION_1"]
NUMERIC_COLUMNS = ["SOLD_QTY", "EXT_PRICE_W_TAX"]

# --- Switches ---
# Accessory roll-up folds an accessory line (cable, adapter, charger...) into the same customer's highest-priced
# item. For brand/model figures that must not move money from one brand to another, so by default an accessory is
# only rolled into an item of the SAME brand; otherwise it stays as its own row.
ROLLUP_SAME_BRAND_ONLY = True
# The Brand Performance cleaner removes every store-day whose total is negative. Off here: a daily/current file
# is usually a partial period, and that rule can hide real returns. Set True to apply it.
REMOVE_NEGATIVE_STORE_DAYS = False
# Store Credit lines (brand or description "Store Credit") are vouchers, not merchandise sales: they are removed up front
# and listed in the "Removal Audit Log". Set False to keep them (they then get UNIT_TYPE "N/A", see UNIT_TYPE_BRAND_RULES).
REMOVE_STORE_CREDITS = True

# Model families, used only when the export has NO MODEL column. A Main Unit whose derived model starts with one of its
# brand's families (longest first) is reported under that family, so colours, sizes and bundle names fold into one model
# ("Ring 5 Silver" -> "Ring 5", "X6 Essentials Bundle ..." -> "X6"). Accessories keep their own full name. Add a new
# product here as: "Brand": ["Family", ...]. Brand and family are compared ignoring case.
MODEL_FAMILIES = {
    "Anker": ["Solix F3000"],
    "Coros": ["NOMAD GPS Watch", "APEX 4 42mm", "APEX 4 46mm", "NOMAD GPS"],
    "DJI": ["Osmo Action 5 Pro", "Osmo Pocket 4P", "Osmo Action 6", "Osmo Pocket 3", "Osmo Pocket 4", "Mavic 4 Pro", "Osmo 360 II", "Mini 5 Pro", "Avata 360", "Osmo 360", "Lito X1", "Air 3S", "Neo 2"],
    "EcoFlow": ["Wave 3"],
    "Fujifilm": ["X-T30 III 13-33mm"],
    "Insta360": ["Antigravity A1", "Link 2","Link 2C Pro", "Link 2 Pro", "Luna Ultra", "Ace Pro 2", "GO Ultra", "X4 Air", "Go 3S", "X3", "X5", "X6"],
    "Instax": ["Mini Link 3 Special", "Mini Evo", "Mini 13"],
    "JBL": ["Clip 5 Bluetooth Speaker"],
    "Kodak": ["Charmera"],
    "Logitech": ["M240 Silent Bluetooth"],
    "Oura": ["Ring 4", "Ring 5"],
    "Polar": ["Loop Gen 2"],
    "Raptor": ["Case Lite Hand Carry 308"],
    "Redmi": ["Watch 5 Active"],
    "Ringconn": ["Gen 2 Air", "Gen 2", "Gen 3"],
    "Suunto": ["Spark"],
    "Wandrd": ["ROGUE V1 Sling 6L", "ROGUE V1 Sling 9L"],
    "Xiaomi": ["Redmi Watch 5 Lite"],
}

# Model merges: a (BRAND, MODEL) pair as exported -> the model it should report under (compared ignoring case and
# extra spaces). Every change is listed in the "Masking Summary" sheet.
MODEL_OVERRIDES = {
    ("INSTA360", "X6 DIVE"): "X6",      # the X6 Dive Bundle is an X6
    ("INSTA360", "ANTIGRAVITY A1 FOLLOW ME"): "ANTIGRAVITY A1",
    ("INSTA360","GO 3S Motorcycle In-Helmet POV"): "GO 3S",
    ("INSTA360", "Link 2 Standard Edition/Arctic"): "LINK 2",
    ("DJI", "DJI Osmo 360 II Limitless Riding Combo"): "DJI Osmo 360 II",
    ("DJI","Osmo Action 6 Street Photography Gift Set"): "Osmo Action 6",
    ("INSTA360", "Insta360 Luna Ultra Fill"): "Luna Ultra",

    
}

# --- Unit type (UNIT_TYPE column: Main Unit / Accessory / N/A) ---
UNIT_MAIN, UNIT_ACCESSORY, UNIT_NA = "Main Unit", "Accessory", "N/A"

# Brands whose every line gets one fixed unit type (brand compared in capitals).
UNIT_TYPE_BRAND_RULES = {
    # Raptor is handled in classify_unit_type: all merchandise is a Main Unit except "Case Accessory ..." lines
    "VESSEL": UNIT_MAIN,          # tool boxes / hard cases are products in their own right
    "STORE CREDIT": UNIT_NA,      # only reached when REMOVE_STORE_CREDITS is False
}

# Exceptions by LONG_DESCRIPTION (matched ignoring case and extra spaces). These beat every other rule.
# Example:  "ECOFLOW HAND FAN - BLACK": "Accessory",
UNIT_TYPE_OVERRIDES: dict = {
    "BOOX MAGNETIC 2-IN1 PALMA 2 PRO - BLUE IRIS": UNIT_ACCESSORY,   # a cover, but the name has no keyword
    "RAPTOR STORAGE ANCHOR TIE DOWN STRAP 3M (MIDNIGHT BLUE)": UNIT_ACCESSORY,
    "RAPTOR STORAGE RIDGE BOX 74 WHEELS": UNIT_ACCESSORY,
    "Insta360 Ace Pro 2 Pocket Printer": UNIT_ACCESSORY,  # a printer is an accessory to the Ace Pro 2
    "ECOFLOW CAMPINGG LIGHT": UNIT_ACCESSORY,  # a light is an accessory to the Ecoflow power stations
    "EcoFlow Folding Umbrella - Black": UNIT_ACCESSORY,  # an umbrella is an accessory to the Ecoflow power stations
    "Insta360 Ultra Wide Lens": UNIT_ACCESSORY,  # a lens is an accessory to the Insta360 cameras
    "Insta360 Ace Pro 2/Ace Pro Screen Protector": UNIT_ACCESSORY,  # a screen protector is an accessory to the Ace Pro 2
    "Insta360 GO Ultra Screen Protector": UNIT_ACCESSORY,  # a screen protector is an accessory to the GO Ultra
    

}

# Brands the interest step must leave alone (compared ignoring case and extra spaces).
IGNORED_INTEREST_BRANDS = {"UG INTEREST AMOUNT"}

# Stores that must never appear in the cleaned output. Every row of these stores is removed automatically and
# listed in the "Removal Audit Log" sheet. Matching ignores case, punctuation and spaces, and also catches names
# that merely contain the text (e.g. "ALLOCATION WAREHOUSE - MAIN"). Add more names here to exclude more stores.
EXCLUDED_STORES = ("ALLOCATION WAREHOUSE",)

# --- Sale/return pair offsetting ---
PAIR_MAX_SPLIT_LINES = 4        # max lines on the split side (e.g. main + accessory + freebie + 1)
PAIR_MAX_DAYS = 31              # max days between rows of one pair; None = no limit
PAIR_SAME_EVENT_DAYS = 3        # rows this close in date count as one exchange/re-ring event and are paired first
PAIR_TOLERANCE_CENTS = 1        # allowed rounding difference (1 = 0.01) between the two sides
PAIR_POOL_LIMIT = 20            # per customer, only the N closest-dated rows are combined (speed guard)
PAIR_ITEM_COLUMNS = ("DESCRIPTION_1", "ITEM_CODE", "LONG_DESCRIPTION")  # item identity used to confirm same-basket returns/re-sales
PAIR_GROUP_POOL_LIMIT = 10      # max lines per side considered for multi-line (N-to-M) basket matches
IGNORED_CUSTOMER_NAMES = {      # shared/placeholder customers: never paired (edit to match your data)
    "", "NAN", "NONE", "N/A", "NA", "UNKNOWN", "GUEST", "WALK-IN", "WALK IN", "WALKIN",
    "CASH", "CASH CUSTOMER", "POS CUSTOMER",
}

# Standard store names (all caps), keyed by the name as it appears in the export. Matching ignores case and extra spaces.
# Same list as the Database Cleaner, written in capitals (the Current/Daily Sales naming).
STORE_NAME_MAP = {
    "ALTITUDE ALABANG TOWN CENTER": "ALTITUDE ALABANG TOWN CENTER",
    "ALTITUDE FESTIVAL MALL": "ALTITUDE FESTIVAL MALL",
    "ALTITUDE GATEWAY MALL": "ALTITUDE GATEWAY MALL",
    "ALTITUDE GLORIETTA": "ALTITUDE GLORIETTA",
    "ALTITUDE GREENBELT 5": "ALTITUDE GREENBELT 5",
    "ALTITUDE MEGAMALL": "ALTITUDE MEGAMALL",
    "ALTITUDE PIONEER": "ALTITUDE PIONEER",
    "ALTITUDE PARK TRIANGLE": "ALTITUDE PARK TRIANGLE",
    "ALTITUDE RPM": "ALTITUDE RPM",
    "ALTITUDE TRINOMA": "ALTITUDE TRINOMA",
    "ALTITUDE CLARK": "ALTITUDE CLARK",
    "ALTITUDE SM NUVALI": "ALTITUDE SM NUVALI",
    "ECOFLOW SM CITY CALAMBA": "ECOFLOW SM CITY CALAMBA",
    "ECOFLOW SM CITY CLARK": "ECOFLOW SM CITY CLARK",
    "ECOFLOW SM CITY FAIRVIEW": "ECOFLOW SM CITY FAIRVIEW",
    "ECOFLOW SM CITY TAYTAY": "ECOFLOW SM CITY TAYTAY",
    "ECOFLOW SM DASMA": "ECOFLOW SM DASMA",
    "ECOFLOW SM GRAND CENTRAL": "ECOFLOW SM GRAND CENTRAL",
    "ECOFLOW SM MALL OF ASIA": "ECOFLOW SM MALL OF ASIA",
    "ECOFLOW SM MARILAO": "ECOFLOW SM MARILAO",
    "ECOFLOW SM MEGAMALL": "ECOFLOW SM MEGAMALL",
    "ECOFLOW SM BAGUIO": "ECOFLOW SM CITY BAGUIO",
    "ECOFLOW SM NUVALI": "ECOFLOW SM NUVALI",
    "ECOFLOW SM NORTH EDSA": "ECOFLOW SM NORTH EDSA",
    "ECOFLOW SM PAMPANGA": "ECOFLOW SM PAMPANGA",
    "INSTA360 FESTIVAL MALL": "INSTA360 FESTIVAL MALL",
    "INSTA360 ROBINSON MANILA": "INSTA360 ROBINSON MANILA",
    "INSTA360 SM MALL OF ASIA": "INSTA360 SM MALL OF ASIA",
    "INSTA360 SM MEGAMALL": "INSTA360 SM MEGAMALL",
    "INSTA360 SM NORTH EDSA": "INSTA360 SM NORTH EDSA",
    "OURA GLORIETTA 1": "OURA GLORIETTA",
    "OURARW": "OURA ROCKWELL",
    "OURA SM AURA": "OURA SM AURA",
    "OURA SM MOA": "OURA SM MOA",
    "OURA SM NORTH EDSA": "OURA SM NORTH EDSA",
    "OURA SM NUVALI": "OURA SM NUVALI",
    "RAPTOR DASMA": "RAPTOR SM DASMA",
    "RAPTOR FESTIVAL MALL": "RAPTOR FESTIVAL MALL",
    "RAPTOR UP TOWN MALL": "RAPTOR UPTOWN MALL",
    "RAP FESTIVAL MALL": "RAPTOR FESTIVAL MALL",
    "RAP SM NORTH EDSA": "RAPTOR SM NORTH EDSA",
    "RAP GATEWAY MALL": "RAPTOR GATEWAY",
    "RAPTOR GLORIETTA 2": "RAPTOR GLORIETTA",
    "RAPTOR GATEWAY": "RAPTOR GATEWAY",
    "RAPTOR GRAND CENTRAL": "RAPTOR GRAND CENTRAL",
    "RAPTOR SM DASMA": "RAPTOR SM DASMA",
    "RAPTOR SM NORTH EDSA": "RAPTOR SM NORTH EDSA",
    "RINGCONN SM BAGUIO": "RINGCONN SM CITY BAGUIO",
    "UG ALABANG": "URBAN GADGETS ALABANG",
    "UG BGC": "URBAN GADGETS BGC",
    "UG UPTOWN MALL": "URBAN GADGETS UPTOWN MALL",
    "UG GREENHILLS": "URBAN GADGETS GREENHILLS",
    "UG MOA": "URBAN GADGETS MALL OF ASIA",
    "UG VERTISNORTH": "URBAN GADGETS VERTIS NORTH",
    "ZENITH EASTWOOD": "ZENITH EASTWOOD",
    "ZENITH GLORIETTA 4": "ZENITH GLORIETTA",
    "ZENITH PIONEER": "ZENITH PIONEER",
    "ZENITH SHANGRILA": "ZENITH SHANGRI-LA",
}

# Store masking: every row of a masked store is moved to its target store name (matched on the start of the name,
# ignoring case and extra spaces). Other stores are never touched.
STORE_MASK = {
    "RAP FESTIVAL MALL": "RAPTOR FESTIVAL MALL",
    "RAP GATEWAY MALL": "RAPTOR GATEWAY",
    "RAP SM NORTH EDSA": "RAPTOR SM NORTH EDSA",
}

STORE_TYPO_FIXES = {
    "ALTITUDE PIONER": "ALTITUDE PIONEER",
}

CHANNEL_PREFIXES = {
    "Altitude": "Altitude",
    "Insta360": "Insta360",
    "EcoFlow": "EcoFlow",
    "Oura": "Oura",
    "Raptor": "Raptor",
    "Ringconn": "Ringconn",
    "Urban Gadgets": "Urban Gadgets",
    "Zenith": "Zenith",
}

# One spelling per brand. A brand found in the file in another case/spelling ("RAPTOR", "ECOFLOW", "PLAUD AI"...)
# is rewritten to the spelling below; brands not listed keep their most common spelling in the file.
KNOWN_BRANDS = (
    "EcoFlow", "Insta360", "DJI", "Raptor", "Oura", "Ringconn", "PlaudAi", "Boox", "Coros", "Garmin", "Polar",
    "Shokz", "Loop", "Earquis", "Occulli", "Enabot", "Yaber", "Rayneo", "Vulcrox", "Fujifilm", "Sony", "Anker",
    "Akaso",
)

# STORE_TYPE: MULTIBRAND or MONOBRAND from the standardized STORE_NAME. A term matches as a whole word, so "UG" does not
# match inside another word. Standard names spell UG stores "URBAN GADGETS ...", so that is listed too. (RAP stores are
# already masked to RAPTOR; "RAP" is kept so an unmasked name still rolls up with Raptor.) No match -> blank.
STORE_TYPE_RULES = (
    ("MULTIBRAND", ("ALTITUDE", "UG", "URBAN GADGETS", "ZENITH")),
    ("MONOBRAND", ("ECOFLOW", "RAPTOR", "RAP", "OURA", "RINGCONN", "INSTA360")),
)

# SALES_DIVISION from the standardized STORE_NAME. A store that is not listed here is left blank.
SALES_DIVISION_STORES = {
    "SALES DIVISION 1": (
        "ALTITUDE MEGAMALL",
        "ALTITUDE RPM",
        "ALTITUDE PARK TRIANGLE",
        "ECOFLOW SM MEGAMALL",
        "ALTITUDE ALABANG TOWN CENTER",
        "ZENITH SHANGRI-LA",
        "OURA SM AURA",
        "ALTITUDE GATEWAY MALL",
        "ALTITUDE GLORIETTA",
        "ALTITUDE GREENBELT 5",
        "OURA GLORIETTA",
        "RAPTOR GATEWAY",
        "RAPTOR GLORIETTA",
        "ZENITH GLORIETTA",
        "ZENITH EASTWOOD",
        "ALTITUDE PIONEER",
        "ZENITH PIONEER",
        "ALTITUDE FESTIVAL MALL",
        "RAPTOR FESTIVAL MALL",
        "ALTITUDE SM NUVALI",
        "ECOFLOW SM NUVALI",
        "OURA SM NUVALI",
        "OURA ROCKWELL",
    ),
    "SALES DIVISION 2": (
        "INSTA360 ROBINSON MANILA",
        "RAPTOR UPTOWN MALL",
        "URBAN GADGETS UPTOWN MALL",
        "URBAN GADGETS BGC",
        "INSTA360 SM NORTH EDSA",
        "INSTA360 SM MEGAMALL",
        "URBAN GADGETS GREENHILLS",
        "URBAN GADGETS VERTIS NORTH",
        "INSTA360 FESTIVAL MALL",
        "INSTA360 SM MALL OF ASIA",
        "URBAN GADGETS ALABANG",
        "URBAN GADGETS MALL OF ASIA",
        "UG MALL OF ASIA",
        "UG VERTIS NORTH",
    ),
    "SALES DIVISION 3": (
        "ECOFLOW SM CITY CALAMBA",
        "ECOFLOW SM DASMA",
        "ECOFLOW SM GRAND CENTRAL",
        "ECOFLOW SM MALL OF ASIA",
        "ECOFLOW SM NORTH EDSA",
        "OURA SM MOA",
        "RAPTOR SM DASMA",
        "ALTITUDE CLARK",
        "ECOFLOW SM CITY CLARK",
        "ECOFLOW SM CITY TAYTAY",
        "ECOFLOW SM PAMPANGA",
        "RAPTOR GRAND CENTRAL",
        "RINGCONN SM CITY BAGUIO",
        "ECOFLOW SM CITY BAGUIO",
        "ALTITUDE TRINOMA",
        "ECOFLOW SM CITY FAIRVIEW",
        "ECOFLOW SM MARILAO",
        "OURA SM NORTH EDSA",
        "RAPTOR SM NORTH EDSA",
        "OURA SMNE",
    ),
}
SALES_DIVISION_BY_STORE = {store: division for division, stores in SALES_DIVISION_STORES.items() for store in stores}

MONTH_ABBR = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
MONTH_FULL = ["JANUARY", "FEBRUARY", "MARCH", "APRIL", "MAY", "JUNE", "JULY", "AUGUST", "SEPTEMBER", "OCTOBER", "NOVEMBER", "DECEMBER"]
MONTH_LOOKUP = {m.upper(): i for i, m in enumerate(MONTH_ABBR, start=1)}

ILLEGAL_XML_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
RE_DMY_TEXT = re.compile(r"^(\d{1,2})[-/. ]([A-Za-z]{3,9})[-/. ,]+(\d{2}|\d{4})$")
RE_ISO = re.compile(r"^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ].*)?$")
RE_SLASH = re.compile(r"^(\d{1,2})/(\d{1,2})/(\d{4}|\d{2})$")
RE_SERIAL_TEXT = re.compile(r"^\d{5}(?:\.\d+)?$")
RE_TIME_SUFFIX = re.compile(r"[T\s]+\d{1,2}:\d{2}.*$")

DATE_DISPLAY_FORMAT = "mm/dd/yyyy"   # how receipt dates are shown in Excel (MM/DD/YYYY)

# =========================================================
# HELPERS
# =========================================================

def normalize_col_name(name: Any) -> str:
    return re.sub(r"[\s_]+", "_", str(name).strip()).strip("_").upper()

def canonical_col_name(name: Any) -> str:
    key = normalize_col_name(name)
    return COLUMN_ALIASES.get(key, key)

def normalize_store_key(name: Any) -> str:
    return " ".join(str(name).split()).upper()

def clean_cell(value: Any) -> Any:
    if isinstance(value, str):
        value = ILLEGAL_XML_CHARS.sub("", value).strip()
        return value if value != "" else None
    return value

def to_text_id(value: Any) -> Any:
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return None
    if isinstance(value, (bool, np.bool_)):
        return str(value)
    if isinstance(value, (int, np.integer)):
        return str(int(value))
    if isinstance(value, (float, np.floating)):
        return str(int(value)) if float(value).is_integer() else str(value)
    return str(value).strip()

def clean_associate(value: Any) -> Optional[str]:
    if value is None or pd.isna(value):
        return None
    text = str(value).strip()
    if not text or text.lower() == "nan":
        return None
    return " ".join(word.capitalize() for word in text.split())

def format_date_columns(ws) -> None:
    """Show RCPT_DATE as MM/DD/YYYY. Cells remain real Excel dates, so sorting, filters and pivots still work."""
    headers = [cell.value for cell in ws[1]]
    for col_idx, name in enumerate(headers, start=1):
        if name == "RCPT_DATE":
            for (cell,) in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx):
                cell.number_format = DATE_DISPLAY_FORMAT

def dates_for_excel(frame: pd.DataFrame) -> pd.DataFrame:
    """Return a copy whose date columns hold calendar dates only (no time-of-day) for Excel output."""
    frame = frame.copy()
    for col in frame.columns:
        if col == "RCPT_DATE" or pd.api.types.is_datetime64_any_dtype(frame[col]):
            frame[col] = pd.to_datetime(frame[col], errors="coerce").dt.date
    return frame

def find_header_row(raw: pd.DataFrame) -> Optional[int]:
    known = set(EXPECTED_COLUMNS) | set(COLUMN_ALIASES)
    best_idx, best_score = None, 0
    for i in range(min(HEADER_SCAN_ROWS, len(raw))):
        score = sum(1 for v in raw.iloc[i].tolist() if isinstance(v, str) and normalize_col_name(v) in known)
        if score > best_score:
            best_idx, best_score = i, score
    return best_idx if best_score >= MIN_HEADER_MATCHES else None

def parse_date_value(value: Any) -> Optional[pd.Timestamp]:
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return None
    if isinstance(value, (datetime.date)):
        ts = pd.Timestamp(value)
        return ts.tz_localize(None).normalize() if ts.tzinfo else ts.normalize()
    if isinstance(value, (int, float, np.integer, np.floating)) and not isinstance(value, bool):
        if 1 <= float(value) < 2958466:
            return (pd.Timestamp("1899-12-30") + pd.Timedelta(days=float(value))).normalize()
        return None
    text = RE_TIME_SUFFIX.sub("", str(value).strip()).strip()  # keep the date only, drop any time-of-day
    if RE_SERIAL_TEXT.match(text):
        return (pd.Timestamp("1899-12-30") + pd.Timedelta(days=float(text))).normalize()
    match = RE_DMY_TEXT.match(text)
    if match:
        day, month_word, year_text = match.groups()
        word = month_word.upper()
        month = MONTH_LOOKUP.get(word[:3])
        if month is None or not MONTH_FULL[month - 1].startswith(word):
            return None
        year = int(year_text)
        year = 2000 + year if len(year_text) <= 2 else year
        try:
            return pd.Timestamp(year=year, month=month, day=int(day))
        except ValueError:
            return None
    match = RE_ISO.match(text)
    if match:
        try:
            return pd.Timestamp(year=int(match.group(1)), month=int(match.group(2)), day=int(match.group(3)))
        except ValueError:
            return None
    match = RE_SLASH.match(text)
    if match:
        first, second, year_text = int(match.group(1)), int(match.group(2)), match.group(3)
        year = int(year_text)
        year = 2000 + year if len(year_text) <= 2 else year
        try:
            return pd.Timestamp(year=year, month=second, day=first)
        except ValueError:
            return None
    return None

def prepare_sheet(raw: pd.DataFrame) -> Optional[pd.DataFrame]:
    """Finds the header row, names the columns and adds SOURCE_ROW (the row number in the original file)."""
    header_idx = find_header_row(raw)
    if header_idx is None:
        return None
    names = [
        canonical_col_name(v) if isinstance(v, str) and v.strip() else f"UNNAMED_{i + 1}"
        for i, v in enumerate(raw.iloc[header_idx].tolist())
    ]
    data = raw.iloc[header_idx + 1:].copy()
    data.columns = names
    data["SOURCE_ROW"] = [int(i) + 1 for i in data.index]   # raw index is 0-based, Excel rows start at 1
    return data.reset_index(drop=True)


# Other ways a brand is written at the start of LONG_DESCRIPTION (brand compared in capitals).
MODEL_BRAND_PREFIXES = {"PLAUDAI": ("Plaud AI", "Plaud")}
RE_MODEL_REGION = re.compile(r"[\s-]*\b(?:INTL|INTERNATIONAL|EU|KR|JP|UK|AU|CN)\s*$", re.I)
RE_MODEL_SIZE = re.compile(r"\s+size\s*\d+\s*$", re.I)

def derive_model(brand: Any, long_description: Any) -> Optional[str]:
    """
    Best-effort MODEL for exports that carry no MODEL column: LONG_DESCRIPTION without the leading brand name, cut at
    the first " - " or "(" (colour, region and pack details) and without a trailing "Size NN". Marketing names that
    cannot be read from the text (RingConn "Gen 3", Oura "Ring 5") come out longer than a hand-kept MODEL, so merge
    them with MODEL_OVERRIDES.
    """
    if long_description is None or (not isinstance(long_description, str) and pd.isna(long_description)):
        return None
    text = " ".join(str(long_description).split())
    brand_text = " ".join(str(brand or "").split())
    for prefix in sorted({brand_text, *MODEL_BRAND_PREFIXES.get(brand_text.upper(), ())}, key=len, reverse=True):
        if prefix and re.match(re.escape(prefix) + r"\b", text, flags=re.I):
            text = re.sub(r"^" + re.escape(prefix) + r"\b[\s:\-]*", "", text, flags=re.I)
            break
    text = re.split(r"\s[-\u2013\u2014]\s|\s*\(", text, maxsplit=1)[0]
    text = RE_MODEL_SIZE.sub("", text)
    text = RE_MODEL_REGION.sub("", text).strip(" -\u2013\u2014,")
    return text or None


def apply_model_families(df: pd.DataFrame, mask_log: list) -> pd.DataFrame:
    """Folds derived models of Main Unit lines into the families listed in MODEL_FAMILIES (see there)."""
    if not MODEL_FAMILIES or "MODEL" not in df.columns or "BRAND" not in df.columns:
        return df
    families = {" ".join(b.split()).upper(): sorted(v, key=len, reverse=True) for b, v in MODEL_FAMILIES.items()}
    cache: dict = {}

    def fold(brand, desc, model):
        if model is None or (not isinstance(model, str) and pd.isna(model)):
            return model
        key = (brand, desc, model)
        if key not in cache:
            result = model
            if classify_unit_type(brand, desc) == UNIT_MAIN:
                up = " ".join(str(model).split()).upper()
                for fam in families.get(" ".join(str(brand or "").split()).upper(), ()):
                    if up == fam.upper() or up.startswith(fam.upper() + " "):
                        result = fam
                        break
            cache[key] = result
        return cache[key]

    before = df["MODEL"].copy()
    df["MODEL"] = [fold(b, d, m) for b, d, m in zip(df["BRAND"], df["LONG_DESCRIPTION"], df["MODEL"])]
    _log_change(mask_log, "Model", "Model family", before, df["MODEL"])
    return df


def clean_model(value: Any) -> Any:
    """MODEL text: single spaces, no leading/trailing blanks. Everything else about the model is left as exported."""
    if isinstance(value, str):
        value = re.sub(r"\s+", " ", value).strip()
        return value or None
    return value


def apply_model_overrides(df: pd.DataFrame, mask_log: list) -> pd.DataFrame:
    """Rewrites MODEL for the (BRAND, MODEL) pairs listed in MODEL_OVERRIDES."""
    if not MODEL_OVERRIDES or "MODEL" not in df.columns or "BRAND" not in df.columns:
        return df
    norm = lambda v: " ".join(str(v or "").split()).upper()
    table = {(norm(b), norm(m)): new for (b, m), new in MODEL_OVERRIDES.items()}
    before = df["MODEL"].copy()
    df["MODEL"] = [table.get((norm(b), norm(m)), m) for b, m in zip(df["BRAND"], df["MODEL"])]
    _log_change(mask_log, "Model", "Model override", before, df["MODEL"])
    return df


def canonical_tag(value: Any) -> Any:
    """Online/Offline spelled one way (the retail files use both cases)."""
    if isinstance(value, str):
        return {"online": "Online", "offline": "Offline"}.get(value.strip().lower(), value.strip() or None)
    return value


def _log_change(mask_log: list, kind: str, rule: str, before: pd.Series, after: pd.Series) -> None:
    """Records which values a masking rule changed (original -> result, with the number of rows)."""
    b = before.fillna("").astype(str)
    a = after.fillna("").astype(str)
    changed = b.ne(a)
    if not changed.any():
        return
    pairs = pd.DataFrame({"o": b[changed], "r": a[changed]}).groupby(["o", "r"]).size()
    for (orig, res), rows in pairs.items():
        mask_log.append({"TYPE": kind, "RULE": rule, "ORIGINAL": orig, "RESULT": res, "ROWS": int(rows)})


def fuzzy_normalize_customers(df: pd.DataFrame, customer_col="CUSTOMER_NAME", threshold=0.85) -> pd.DataFrame:
    """
    Standardizes customer names with minor typos using fuzzy matching (same result as the other cleaners).
    A name is mapped to the first-seen similar name (difflib ratio >= threshold); the highest ratio wins, ties go to
    the later name in sort order, exactly like difflib.get_close_matches. To make that fast, the candidates are
    first narrowed with difflib's own cheap upper bound (shared-character count), computed for all candidates at
    once with numpy, so the slow ratio() only runs on the few names that can still qualify.
    """
    if customer_col not in df.columns:
        return df

    df[customer_col] = df[customer_col].fillna("").astype(str).str.strip().str.upper()
    unique_names = [name for name in df[customer_col].unique() if name and name != "NAN"]

    alphabet = {ch: i for i, ch in enumerate(sorted({ch for name in unique_names for ch in name}))}
    width = max(len(alphabet), 1)

    def count_vector(name: str) -> np.ndarray:
        vec = np.zeros(width, dtype=np.uint16)
        for ch in name:
            vec[alphabet[ch]] += 1
        return vec

    name_mapping: dict = {}
    # per length: kept names + their character-count matrix
    kept_names: dict = {}
    kept_counts: dict = {}
    matcher = difflib.SequenceMatcher()

    for name in unique_names:
        la = len(name)
        low = max(1, int(math.floor(la * threshold / (2 - threshold))) - 1)
        high = int(math.ceil(la * (2 - threshold) / threshold)) + 1
        vec = count_vector(name)
        best = None            # (ratio, candidate) - same tie rule as get_close_matches (max of (ratio, string))
        matcher.set_seq2(name)
        for n in range(low, high + 1):
            names_n = kept_names.get(n)
            if not names_n:
                continue
            mat = kept_counts[n]
            shared = np.minimum(mat, vec).sum(axis=1, dtype=np.int32)
            # difflib quick_ratio upper bound: 2 * shared / (len(a) + len(b)) must reach the cutoff
            possible = np.flatnonzero(2.0 * shared >= threshold * (n + la))
            for j in possible:
                cand = names_n[j]
                matcher.set_seq1(cand)
                if matcher.real_quick_ratio() >= threshold and matcher.quick_ratio() >= threshold:
                    r = matcher.ratio()
                    if r >= threshold and (best is None or (r, cand) > best):
                        best = (r, cand)
        if best is not None:
            name_mapping[name] = best[1]
        else:
            kept_names.setdefault(la, []).append(name)
            prev = kept_counts.get(la)
            kept_counts[la] = vec[None, :] if prev is None else np.vstack([prev, vec])
            name_mapping[name] = name

    df[customer_col] = df[customer_col].map(lambda x: name_mapping.get(x, x))
    return df

# =========================================================
# STORES: exclusion, masking, standard names
# =========================================================

def standardize_store_names(df: pd.DataFrame, mask_log: list) -> list:
    """
    STORE_NAME -> one standard, all-caps name per store:
      1. store masking (RAP ... -> RAPTOR ..., matched on the start of the name)   2. typo fixes
      3. the standard name list (STORE_NAME_MAP)
    A store that is in none of the lists keeps its (upper-cased, single-spaced) name and is returned so the app can
    warn about it.
    """
    lookup = {normalize_store_key(k): v for k, v in STORE_NAME_MAP.items()}
    standard = {normalize_store_key(v): v for v in STORE_NAME_MAP.values()}
    cache: dict = {}
    unmapped: set = set()

    def fix(value):
        if not isinstance(value, str):
            return value
        if value in cache:
            return cache[value]
        key = normalize_store_key(value)
        for wrong, correct in STORE_MASK.items():
            if key.startswith(wrong):
                key = correct + key[len(wrong):]
                break
        for wrong, correct in STORE_TYPO_FIXES.items():
            if key.startswith(wrong):
                key = correct + key[len(wrong):]
        result = lookup.get(key) or standard.get(key)
        if result is None:
            unmapped.add(key)
            result = key
        cache[value] = result
        return result

    before = df["STORE_NAME"].map(lambda v: normalize_store_key(v) if isinstance(v, str) else v)
    df["STORE_NAME"] = df["STORE_NAME"].map(fix)
    _log_change(mask_log, "Store", "Store masking / standard store name", before, df["STORE_NAME"])
    return sorted(unmapped)


def store_type_of(name: Any) -> Optional[str]:
    """MULTIBRAND / MONOBRAND for a standardized STORE_NAME (see STORE_TYPE_RULES); None when no rule matches."""
    if not isinstance(name, str):
        return None
    key = normalize_store_key(name)
    for label, terms in STORE_TYPE_RULES:
        if any(re.search(rf"(?<![A-Z0-9]){re.escape(t)}(?![A-Z0-9])", key) for t in terms):
            return label
    return None


def channel_of(name: Any) -> Optional[str]:
    if not isinstance(name, str):
        return None
    key = normalize_store_key(name)
    return next((label for prefix, label in CHANNEL_PREFIXES.items() if key.startswith(normalize_store_key(prefix))), None)


# =========================================================
# BRANDS: special-brand masking and one spelling per brand
# =========================================================

def clean_special_brands(df: pd.DataFrame, audit_log: list, mask_log: list) -> pd.DataFrame:
    """
    Brand masking:
      JINKO              -> the brand named at the start of LONG_DESCRIPTION (e.g. "Raptor Drinkware ..." -> Raptor);
                            stays JINKO when the description does not start with a known brand
      "*" + Akaso desc   -> Akaso
      PLAUD / PLAUDAI    -> PlaudAi
      ZZ                 -> the first word of LONG_DESCRIPTION, except Paper Bags, which stay ZZ until
                            remove_zz_paper_bags() removes them at the end of the run
    """
    if "BRAND" not in df.columns or "LONG_DESCRIPTION" not in df.columns:
        return df

    def brand_now() -> pd.Series:
        return df["BRAND"].fillna("").astype(str).str.strip()

    def desc_now() -> pd.Series:
        return df["LONG_DESCRIPTION"].fillna("").astype(str)

    # JINKO -> real brand from the description
    before = brand_now()
    mask_jinko = before.str.upper().eq("JINKO")
    if mask_jinko.any():
        known = {b.casefold(): b for b in KNOWN_BRANDS}
        for b in before.unique():
            if b and b.upper() not in ("JINKO", "*", "ZZ"):
                known.setdefault(b.casefold(), b)
        first_word = desc_now()[mask_jinko].str.split().str[0].fillna("")
        resolved = first_word.map(lambda w: known.get(w.casefold()))
        hit = resolved.dropna()
        if len(hit):
            df.loc[hit.index, "BRAND"] = hit
        _log_change(mask_log, "Brand", "Jinko -> brand in description", before, brand_now())

    # "*" + Akaso
    before = brand_now()
    mask_akaso = before.eq("*") & desc_now().str.contains("Akaso", case=False, na=False)
    df.loc[mask_akaso, "BRAND"] = "Akaso"
    _log_change(mask_log, "Brand", "* + Akaso description -> Akaso", before, brand_now())

    # Plaud
    before = brand_now()
    mask_plaud = before.str.upper().str.contains("PLAUD", na=False)
    df.loc[mask_plaud, "BRAND"] = "PlaudAi"
    _log_change(mask_log, "Brand", "Plaud -> PlaudAi", before, brand_now())

    # ZZ
    before = brand_now()
    mask_zz = before.str.upper().eq("ZZ")
    if mask_zz.any():
        long_desc = desc_now()
        has_paper_bag = long_desc.str.contains("Paper Bag", case=False, na=False)
        # Paper Bag rows are kept here; remove_zz_paper_bags() removes them at the very end of the run
        rename = mask_zz & ~has_paper_bag
        if rename.any():
            df.loc[rename, "BRAND"] = long_desc[rename].map(lambda d: d.split()[0].capitalize() if d.split() else "ZZ")
        _log_change(mask_log, "Brand", "ZZ -> first word of description", before, brand_now())
    return df

def remove_zz_paper_bags(df: pd.DataFrame, audit_log: list) -> pd.DataFrame:
    """
    Final ZZ step. Runs once every other ZZ / interest / pairing / roll-up step is finished: any row that is
    still brand ZZ and tagged Paper Bag is removed (whatever its price) and logged in the audit sheet.
    """
    if "BRAND" not in df.columns or "LONG_DESCRIPTION" not in df.columns:
        return df
    is_zz = df["BRAND"].fillna("").astype(str).str.strip().str.upper().eq("ZZ")
    has_paper_bag = df["LONG_DESCRIPTION"].fillna("").astype(str).str.contains("Paper Bag", case=False, na=False)
    mask = is_zz & has_paper_bag
    if not mask.any():
        return df
    removed_rows = df[mask].copy()
    removed_rows["REMOVAL_REASON"] = "ZZ Brand Paper Bag"
    audit_log.append(removed_rows)
    return df[~mask].reset_index(drop=True)



def unify_brand_spelling(df: pd.DataFrame, mask_log: list) -> pd.DataFrame:
    """One spelling per brand: KNOWN_BRANDS first, then the most common spelling found in the file."""
    brand = df["BRAND"].fillna("").astype(str).map(lambda v: re.sub(r"\s+", " ", v).strip())
    lookup = {b.casefold(): b for b in KNOWN_BRANDS}
    for spelling in brand[brand != ""].value_counts().index:      # most common spelling first
        lookup.setdefault(spelling.casefold(), spelling)
    unified = brand.map(lambda b: lookup.get(b.casefold(), b) if b else None)
    _log_change(mask_log, "Brand", "One spelling per brand", df["BRAND"], unified)
    df["BRAND"] = unified
    return df


# =========================================================
# SALE / RETURN PAIR OFFSETTING (same logic as the other cleaners)
# =========================================================

PAIR_LATE_ENABLED = True        # second pass: match a leftover return to an EARLIER sale outside the normal window
PAIR_LATE_MAX_DAYS = 366        # max days between the sale and the late return (None = no limit)


def _date_span_days(rows: list, date_list: list) -> int:
    """Days between the earliest and latest receipt date among `rows` (0 if dates are unknown)."""
    stamps = [date_list[i] for i in rows if pd.notna(date_list[i])]
    return (max(stamps) - min(stamps)).days if len(stamps) >= 2 else 0


def _nearest_rows(pool: list, anchor: int, date_list: list, window) -> list:
    """Rows from `pool` closest in date to `anchor`, inside the matching window and capped in size."""
    anchor_date = date_list[anchor]
    scored = []
    for i in pool:
        gap = 0
        if pd.notna(anchor_date) and pd.notna(date_list[i]):
            gap = abs((date_list[i] - anchor_date).days)
        if window is not None and gap > window:
            continue
        scored.append((gap, i))
    scored.sort()
    return [i for _, i in scored[:PAIR_POOL_LIMIT]]


def _clean_item_key(value) -> str:
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return ""
    if isinstance(value, (float, np.floating)) and float(value).is_integer():
        value = int(value)
    return " ".join(str(value).split()).upper()


def _item_keys_and_qtys(df: pd.DataFrame) -> tuple:
    """Per-row item identity (first non-empty of PAIR_ITEM_COLUMNS) and absolute quantity."""
    cols = [c for c in PAIR_ITEM_COLUMNS if c in df.columns]
    if cols:
        per_col = [[_clean_item_key(v) for v in df[c].tolist()] for c in cols]
        keys = [next((k for k in vals if k), "") for vals in zip(*per_col)]
    else:
        keys = [""] * len(df)
    if "SOLD_QTY" in df.columns:
        qtys = pd.to_numeric(df["SOLD_QTY"], errors="coerce").abs().round().fillna(1).astype(int).clip(lower=1).tolist()
    else:
        qtys = [1] * len(df)
    return keys, qtys


def _signature(rows, item_keys: list, qtys: list) -> tuple:
    """What a set of lines contains: {item: total quantity}, order-independent."""
    contents: dict = {}
    for i in rows:
        contents[item_keys[i]] = contents.get(item_keys[i], 0) + qtys[i]
    return tuple(sorted(contents.items()))


def _late_return_ok(neg_rows, pos_rows, cents: list, date_list: list, item_keys: list, qtys: list, grouped: bool) -> bool:
    """
    Strict gate for the late-return pass (the gap is long, so the amount alone is not enough evidence):
      - the SALE must be dated on or before the RETURN (a December return can undo a June sale, not the reverse)
      - the main (largest) line on each side must be the SAME item (non-empty) and the same quantity
        (a multi-line basket match already proves identical items and quantities, so it skips this check)
    """
    sale_dates = [date_list[j] for j in pos_rows]
    return_dates = [date_list[i] for i in neg_rows]
    if any(pd.isna(d) for d in sale_dates + return_dates):
        return False
    if max(sale_dates) > min(return_dates):
        return False
    if grouped:
        return True
    main_neg = max(neg_rows, key=lambda i: abs(cents[i]))
    main_pos = max(pos_rows, key=lambda j: abs(cents[j]))
    return bool(item_keys[main_neg]) and item_keys[main_neg] == item_keys[main_pos] and qtys[main_neg] == qtys[main_pos]


def _find_pair_candidates(neg: list, pos: list, cents: list, date_list: list, item_keys: list, qtys: list,
                          window=PAIR_MAX_DAYS, late_pass: bool = False) -> list:
    """
    Builds every possible (returns <-> sales) match for one customer where the amounts cancel out:
      - 1 sale line   <-> 1..N return lines  (basket returned as main + accessory/freebie lines,
                                              repurchased as a single full-price line)
      - 1 return line <-> 2..N sale lines    (the reverse split)
      - 2..N returns  <-> 2..N sales         (same items and quantities returned and re-sold, with the
                                              price re-allocated between the lines; totals must cancel)
    Row ORDER in the file is deliberately ignored: a return may be listed before its sale.
    `window` is the max day span of one match (None = no limit). With late_pass=True the strict
    late-return gate (_late_return_ok) is applied to every candidate.
    """
    found = []

    def consider(neg_rows: tuple, pos_rows: tuple, grouped: bool = False) -> None:
        members = list(neg_rows) + list(pos_rows)
        span = _date_span_days(members, date_list)
        if window is not None and span > window:
            return
        if late_pass and not _late_return_ok(neg_rows, pos_rows, cents, date_list, item_keys, qtys, grouped):
            return
        found.append((span, len(members), min(members), neg_rows, pos_rows))

    # All lines on one side have the same sign, so a line larger than the other side's total can never be part of
    # the match, and a pool that cannot reach the total is skipped: this only removes impossible combinations.
    def _usable(pool: list, target: int) -> list:
        pool = [i for i in pool if abs(cents[i]) <= target + PAIR_TOLERANCE_CENTS]
        return pool if sum(abs(cents[i]) for i in pool) >= target - PAIR_TOLERANCE_CENTS else []

    for p in pos:
        pool = _usable(_nearest_rows(neg, p, date_list, window), abs(cents[p]))
        for k in range(1, min(PAIR_MAX_SPLIT_LINES, len(pool)) + 1):
            for combo in combinations(pool, k):
                if abs(sum(cents[i] for i in combo) + cents[p]) <= PAIR_TOLERANCE_CENTS:
                    consider(combo, (p,))

    for n in neg:
        pool = _usable(_nearest_rows(pos, n, date_list, window), abs(cents[n]))
        for k in range(2, min(PAIR_MAX_SPLIT_LINES, len(pool)) + 1):
            for combo in combinations(pool, k):
                if abs(sum(cents[i] for i in combo) + cents[n]) <= PAIR_TOLERANCE_CENTS:
                    consider((n,), combo)

    # Multi-line baskets: identical items/quantities on both sides, totals cancel, per-line prices may differ.
    shared = {item_keys[i] for i in neg if item_keys[i]} & {item_keys[j] for j in pos if item_keys[j]}
    neg_pool = [i for i in neg if item_keys[i] in shared][:PAIR_GROUP_POOL_LIMIT]
    pos_pool = [j for j in pos if item_keys[j] in shared][:PAIR_GROUP_POOL_LIMIT]
    if len(neg_pool) >= 2 and len(pos_pool) >= 2:
        for kn in range(2, min(PAIR_MAX_SPLIT_LINES, len(neg_pool)) + 1):
            for neg_combo in combinations(neg_pool, kn):
                contents = _signature(neg_combo, item_keys, qtys)
                wanted = {item for item, _ in contents}
                neg_total = sum(cents[i] for i in neg_combo)
                pool = [j for j in pos_pool if item_keys[j] in wanted]
                for kp in range(2, min(PAIR_MAX_SPLIT_LINES, len(pool)) + 1):
                    for pos_combo in combinations(pool, kp):
                        if (abs(neg_total + sum(cents[j] for j in pos_combo)) <= PAIR_TOLERANCE_CENTS
                                and _signature(pos_combo, item_keys, qtys) == contents):
                            consider(neg_combo, pos_combo, grouped=True)

    return found


def _pair_priority(span: int, size: int, first_row: int) -> tuple:
    if span <= PAIR_SAME_EVENT_DAYS:
        return (0, span, size, first_row)   # same exchange event: tightest in time first
    return (1, size, span, first_row)       # otherwise: simplest line-for-line match first


def remove_customer_sale_return_pairs(df: pd.DataFrame, audit_log: list, price_col="EXT_PRICE_W_TAX") -> pd.DataFrame:
    """
    Offsets returns against the sale that cancels them, per customer, so only unmatched
    (genuine) returns remain.

    PASS 1 (normal window, PAIR_MAX_DAYS)
    - Handles split baskets: several return lines (main + accessory + freebie) that add up to one
      repurchased line, the reverse, and the same items returned and re-sold with the price
      re-allocated between lines (multi-line to multi-line, confirmed by item code and quantity).
    - Independent of row order (return-sale-sale or sale-return-sale give the same result) and of
      the associate / receipt number.
    - Several separate pairs per customer are matched independently (not "all returns vs one sale").
    - Return + repurchase within PAIR_SAME_EVENT_DAYS are paired first (exchange / re-ring);
      after that the simplest line-for-line matches win. A row is used at most once.

    PASS 2 (late returns, PAIR_LATE_MAX_DAYS) - only on rows PASS 1 left unmatched:
    - A return that arrives long after its sale (e.g. bought in June, returned in December) is matched
      to that EARLIER sale. Because the gap is long, the match must be strict: the sale is dated on or
      before the return, the main line is the same item and quantity, and the amounts cancel.
      Closest-in-time wins. Rows are labelled "Late" in the audit log.

    - Every removed row goes to the audit log with a PAIR_ID so each match can be reviewed.
    """
    if price_col not in df.columns or "CUSTOMER_NAME" not in df.columns:
        return df

    df = df.reset_index(drop=True)
    cents = (pd.to_numeric(df[price_col], errors="coerce").fillna(0) * 100).round().astype("int64").tolist()
    if not any(c < 0 for c in cents):
        return df

    if "RCPT_DATE" in df.columns:
        date_list = pd.to_datetime(df["RCPT_DATE"], errors="coerce").tolist()
    else:
        date_list = [pd.NaT] * len(df)
    item_keys, qtys = _item_keys_and_qtys(df)

    customers = df["CUSTOMER_NAME"].fillna("").astype(str).str.strip().str.upper()
    chosen = []

    for cust, rows in customers.groupby(customers, sort=False).indices.items():
        if cust in IGNORED_CUSTOMER_NAMES:
            continue
        rows = [int(i) for i in rows]
        neg = [i for i in rows if cents[i] < 0]
        pos = [i for i in rows if cents[i] > 0]
        if not neg or not pos:
            continue

        used: set = set()

        candidates = _find_pair_candidates(neg, pos, cents, date_list, item_keys, qtys, window=PAIR_MAX_DAYS)
        candidates.sort(key=lambda c: _pair_priority(c[0], c[1], c[2]))
        for span, _, _, neg_rows, pos_rows in candidates:
            members = set(neg_rows) | set(pos_rows)
            if members & used:
                continue
            used |= members
            chosen.append((cust, span, neg_rows, pos_rows, False))

        if PAIR_LATE_ENABLED:
            neg_left = [i for i in neg if i not in used]
            pos_left = [i for i in pos if i not in used]
            if neg_left and pos_left:
                late = _find_pair_candidates(neg_left, pos_left, cents, date_list, item_keys, qtys,
                                             window=PAIR_LATE_MAX_DAYS, late_pass=True)
                late.sort(key=lambda c: (c[1], c[0], c[2]))   # fewest lines, then closest in time
                for span, _, _, neg_rows, pos_rows in late:
                    members = set(neg_rows) | set(pos_rows)
                    if members & used:
                        continue
                    used |= members
                    chosen.append((cust, span, neg_rows, pos_rows, True))

    if not chosen:
        return df

    drop_positions = []
    for pair_id, (cust, span, neg_rows, pos_rows, is_late) in enumerate(chosen, start=1):
        members = list(neg_rows) + list(pos_rows)
        block = df.iloc[members].copy()
        kind = "Late " if is_late else ""
        block["REMOVAL_REASON"] = [
            f"Customer-Level Matched {kind}Return Set ({cust})" if cents[i] < 0
            else f"Customer-Level Matched {kind}Sale Counterpart ({cust})"
            for i in members
        ]
        block["PAIR_ID"] = pair_id
        block["PAIR_DATE_SPAN_DAYS"] = span
        audit_log.append(block)
        drop_positions.extend(members)

    return df.drop(index=drop_positions).reset_index(drop=True)


def remove_orphaned_returns(df: pd.DataFrame, audit_log: list, price_col="EXT_PRICE_W_TAX") -> pd.DataFrame:
    """
    Removes return lines that have no sale to belong to. Run it AFTER the sale/return pairing.
    A leftover return is orphaned when no remaining sale line has the same customer AND the same item.
    Partial returns (the sale is still in the file, for a different amount) are kept.
    """
    if price_col not in df.columns or "CUSTOMER_NAME" not in df.columns:
        return df

    df = df.reset_index(drop=True)
    amounts = pd.to_numeric(df[price_col], errors="coerce").fillna(0).tolist()
    item_keys, _ = _item_keys_and_qtys(df)
    customers = df["CUSTOMER_NAME"].fillna("").astype(str).str.strip().str.upper().tolist()

    sold = {(c, k) for c, k, a in zip(customers, item_keys, amounts) if a > 0}
    orphaned = pd.Series([a < 0 and (c, k) not in sold
                          for c, k, a in zip(customers, item_keys, amounts)], index=df.index, dtype=bool)
    if not orphaned.any():
        return df

    block = df[orphaned].copy()
    block["REMOVAL_REASON"] = "Orphaned Return (no matching sale)"
    audit_log.append(block)
    return df[~orphaned].reset_index(drop=True)


# =========================================================
# INTEREST (matching + audit, same logic as the Database cleaner)
# Records what the interest step did so it can be checked in the "Removal Audit Log" sheet.
# =========================================================

INTEREST_MATCH_LABELS = {
    1: "Receipt + Customer",
    2: "Store + Customer + Same Date",
    3: "Store + Customer, Nearest Date",
    4: "Customer Only, Nearest Date (Other Store)",
}


def _receipt_key(frame: pd.DataFrame) -> pd.Series:
    """One text key per receipt + customer (same grouping the interest step uses)."""
    return frame["RECEIPT_NO"].astype(str) + "||" + frame["CUSTOMER_NAME"].fillna("").astype(str)


def _sale_sums_by_receipt(frame: pd.DataFrame, price_col: str) -> pd.Series:
    """Total sale amount per receipt + customer. Called before and after the interest step."""
    amounts = pd.to_numeric(frame[price_col], errors="coerce").fillna(0)
    return amounts.groupby(_receipt_key(frame).to_numpy()).sum()


def _interest_store_key(frame: pd.DataFrame) -> pd.Series:
    """Store identifier per row: STORE_CODE when filled in, otherwise STORE_NAME."""
    out = pd.Series("", index=frame.index, dtype=object)
    if "STORE_NAME" in frame.columns:
        out = frame["STORE_NAME"].fillna("").astype(str).str.strip().str.upper()
    if "STORE_CODE" in frame.columns:
        code = frame["STORE_CODE"].fillna("").astype(str).str.strip().str.upper()
        out = out.mask(code.ne("") & code.ne("NAN"), code)
    return out


def match_interest_to_sales(interest: pd.DataFrame, main: pd.DataFrame, price_col: str) -> pd.DataFrame:
    """
    Finds the sale receipt each interest line belongs to. Tiers are tried in order; the first hit wins:
      1  same RECEIPT_NO + CUSTOMER_NAME                      (the original rule)
      2  same store + customer + receipt date                 (receipt numbers differ)
      3  same store + customer, nearest receipt date
      4  same customer, nearest receipt date, any store       (last resort so interest is not left unpaired)
    When several receipts qualify, the closest date wins, then the largest receipt total.
    Shared/placeholder customers (IGNORED_CUSTOMER_NAMES: blank, WALK-IN, CASH...) only use tier 1 or 2,
    so their interest is never attached to an unrelated day or store.
    Returns one row per interest line (same index): TARGET_RECEIPT, TARGET_CUSTOMER, TIER (0 = no match).
    """
    def keys(frame):
        k = pd.DataFrame(index=frame.index)
        k["rk"] = frame["RECEIPT_NO"].fillna("").astype(str)
        k["ck"] = frame["CUSTOMER_NAME"].fillna("").astype(str)
        k["sk"] = _interest_store_key(frame)
        k["dt"] = (pd.to_datetime(frame["RCPT_DATE"], errors="coerce")
                   if "RCPT_DATE" in frame.columns else pd.NaT)
        return k

    mk, ik = keys(main), keys(interest)
    mk["rcpt"] = main["RECEIPT_NO"]
    mk["cust"] = main["CUSTOMER_NAME"].fillna("")
    mk["amt"] = pd.to_numeric(main[price_col], errors="coerce").fillna(0)
    rec = (mk.groupby(["rk", "ck"], sort=False)
             .agg(rcpt=("rcpt", "first"), cust=("cust", "first"), sk=("sk", "first"),
                  dt=("dt", "first"), total=("amt", "sum"))
             .reset_index())
    rec["cn"] = rec["ck"].str.strip().str.upper()
    exact = {(r, c): i for i, (r, c) in enumerate(zip(rec["rk"], rec["ck"]))}
    by_customer = {cn: grp for cn, grp in rec.groupby("cn", sort=False)}

    def pick(cands, dt):
        if pd.notna(dt):
            gap = (pd.to_datetime(cands["dt"]) - dt).abs().dt.days.fillna(10 ** 6)
        else:
            gap = pd.Series(0, index=cands.index)
        order = pd.DataFrame({"gap": gap, "neg_total": -cands["total"]}).sort_values(["gap", "neg_total"], kind="stable")
        return order.index[0]

    n = len(interest)
    tgt_rcpt, tgt_cust, tiers = [None] * n, [None] * n, [0] * n
    cache = {}
    for pos, (rk, ck, sk, dt) in enumerate(zip(ik["rk"], ik["ck"], ik["sk"], ik["dt"])):
        hit, tier = exact.get((rk, ck)), 1
        if hit is None:
            cn = ck.strip().upper()
            ckey = (cn, sk, dt if pd.notna(dt) else None)
            if ckey not in cache:
                found, found_tier = None, 0
                cands = by_customer.get(cn)
                if cands is not None and not cands.empty:
                    placeholder = cn in IGNORED_CUSTOMER_NAMES
                    same_store = cands[cands["sk"] == sk]
                    if pd.notna(dt):
                        same_day = same_store[pd.to_datetime(same_store["dt"]) == dt]
                        if not same_day.empty:
                            found, found_tier = pick(same_day, dt), 2
                    if found is None and not placeholder and not same_store.empty:
                        found, found_tier = pick(same_store, dt), 3
                    if found is None and not placeholder:
                        found, found_tier = pick(cands, dt), 4
                cache[ckey] = (found, found_tier)
            hit, tier = cache[ckey]
        if hit is not None:
            tgt_rcpt[pos], tgt_cust[pos], tiers[pos] = rec.at[hit, "rcpt"], rec.at[hit, "cust"], tier

    return pd.DataFrame({"TARGET_RECEIPT": pd.Series(tgt_rcpt, dtype=object).to_numpy(),
                         "TARGET_CUSTOMER": pd.Series(tgt_cust, dtype=object).to_numpy(),
                         "TIER": tiers}, index=interest.index)


def build_interest_audit(interest_rows, sums_before, sums_after, price_col,
                         applied_reason, unapplied_reason, applied_mask=None, matches=None):
    """
    One audit row per interest line, with:
      INTEREST_AMOUNT          this line's interest amount
      INTEREST_MATCH_METHOD    which rule paired the line with a sale receipt
      MATCHED_RECEIPT_NO       the sale receipt the interest was added to
      RECEIPT_INTEREST_TOTAL   all interest added to that sale receipt     (first line of each receipt only)
      INTEREST_ADDED_TO_SALES  how much the sale lines actually went up    (first line of each receipt only)
      INTEREST_VARIANCE        total minus added; should be 0.00           (first line of each receipt only)
      INTEREST_CHECK           OK / MISMATCH / NOT APPLIED                 (every line)
    Receipt-level figures are filled once per receipt so the columns can be summed without double counting.
    """
    audit = interest_rows.copy()
    key = _receipt_key(audit)
    tier = np.zeros(len(audit), dtype=int)
    if matches is not None:
        tier = matches["TIER"].to_numpy().astype(int)
        target_key = [f"{r}||{c}" for r, c in zip(matches["TARGET_RECEIPT"], matches["TARGET_CUSTOMER"])]
        key = pd.Series(np.where(tier > 0, np.array(target_key, dtype=object), key.to_numpy()), index=audit.index)
    amount = pd.to_numeric(audit[price_col], errors="coerce").fillna(0)

    receipt_total = key.map(amount.groupby(key.to_numpy()).sum()).astype(float)
    added = key.map(sums_after.sub(sums_before, fill_value=0)).astype(float).fillna(0)
    variance = receipt_total - added

    if applied_mask is None:
        applied = key.isin(sums_before.index).to_numpy()
    else:
        applied = np.asarray(applied_mask, dtype=bool)
    off_total = variance.abs().to_numpy() > 0.005
    first = ~key.duplicated().to_numpy()

    reasons = np.where(applied, applied_reason, unapplied_reason).astype(object)
    for t, label in INTEREST_MATCH_LABELS.items():
        if t > 1:
            reasons[(tier == t) & applied] = f"{applied_reason} - Matched By {label}"
    audit["REMOVAL_REASON"] = reasons
    audit["INTEREST_AMOUNT"] = amount.round(2).to_numpy()
    if matches is not None:
        audit["INTEREST_MATCH_METHOD"] = [INTEREST_MATCH_LABELS.get(int(t), "No Matching Sale Found") for t in tier]
        audit["MATCHED_RECEIPT_NO"] = matches["TARGET_RECEIPT"].to_numpy()
    for col, vals in (("RECEIPT_INTEREST_TOTAL", receipt_total),
                      ("INTEREST_ADDED_TO_SALES", added),
                      ("INTEREST_VARIANCE", variance)):
        audit[col] = np.where(first, vals.round(2).to_numpy(), np.nan)
    audit["INTEREST_CHECK"] = np.where(~applied, "NOT APPLIED", np.where(off_total, "MISMATCH", "OK"))
    return audit

def apply_interest_lines(df: pd.DataFrame, audit_log: list) -> pd.DataFrame:
    """
    Interest lines (BRAND, LONG_DESCRIPTION or DESCRIPTION_1 containing "INTEREST") are added to the largest sale
    line of the receipt they belong to (see match_interest_to_sales for how the receipt is found) and removed as
    separate rows. Interest with no sale to join stays as its own row. Rows of an ignored brand
    (IGNORED_INTEREST_BRANDS, e.g. "UG Interest Amount") are never treated as interest. Every interest line is
    written to the audit log with a check that the amounts add up.
    """
    def contains_interest(column: str) -> pd.Series:
        if column not in df.columns:
            return pd.Series(False, index=df.index)
        return df[column].astype(str).str.contains("INTEREST", case=False, na=False) & df[column].notna()

    interest_mask = contains_interest("BRAND") | contains_interest("LONG_DESCRIPTION") | contains_interest("DESCRIPTION_1")
    ignored_brand = (
        df["BRAND"].fillna("").astype(str).str.replace(r"\s+", " ", regex=True).str.strip().str.upper()
        .isin(IGNORED_INTEREST_BRANDS)
    )
    interest_mask = interest_mask & ~ignored_brand
    if not (interest_mask.any() and "RECEIPT_NO" in df.columns and "CUSTOMER_NAME" in df.columns):
        return df

    df["CUSTOMER_NAME"] = df["CUSTOMER_NAME"].fillna("")
    interest = df[interest_mask]
    main = df[~interest_mask].copy()
    interest_sales_before = _sale_sums_by_receipt(main, "EXT_PRICE_W_TAX")  # audit only

    interest_matches = match_interest_to_sales(interest, main, "EXT_PRICE_W_TAX")
    interest_hit = interest_matches["TIER"].to_numpy() > 0
    totals = interest.loc[interest_hit, "EXT_PRICE_W_TAX"].groupby(
        [interest_matches.loc[interest_hit, "TARGET_RECEIPT"].rename("RECEIPT_NO"),
         interest_matches.loc[interest_hit, "TARGET_CUSTOMER"].rename("CUSTOMER_NAME")]
    ).sum()
    amounts = main["EXT_PRICE_W_TAX"].fillna(0)
    target = amounts.groupby([main["RECEIPT_NO"], main["CUSTOMER_NAME"]]).idxmax()

    matched = totals.index.intersection(target.index)
    rows = target.loc[matched].values
    main.loc[rows, "EXT_PRICE_W_TAX"] = (
        main.loc[rows, "EXT_PRICE_W_TAX"].fillna(0).values + totals.loc[matched].values
    )

    is_matched = (
        pd.MultiIndex.from_arrays([interest_matches["TARGET_RECEIPT"], interest_matches["TARGET_CUSTOMER"]]).isin(matched)
        & interest_hit
    )
    out = pd.concat([main, interest[~is_matched]], ignore_index=True)
    audit_log.append(build_interest_audit(
        interest, interest_sales_before, _sale_sums_by_receipt(main, "EXT_PRICE_W_TAX"), "EXT_PRICE_W_TAX",
        applied_reason="Interest Line - Added To Largest Sale Line On Receipt",
        unapplied_reason="Interest Line - NOT ADDED (no sale line found by receipt, store + customer, or customer; kept as its own row)",
        applied_mask=is_matched,
        matches=interest_matches,
    ))
    return out


# =========================================================
# ACCESSORIES, NEGATIVE STORE-DAYS
# =========================================================

def roll_up_accessories(df: pd.DataFrame, price_col="EXT_PRICE_W_TAX") -> pd.DataFrame:
    """
    Rolls the value of adapter / cable / charger / pouch / socket / accessory lines into the same customer's
    highest-priced item and drops the accessory line. With ROLLUP_SAME_BRAND_ONLY the item must be of the same
    brand; an accessory with no such item stays as its own row. Shared/placeholder customers (IGNORED_CUSTOMER_NAMES)
    are never rolled up: "WALK-IN" is many different people, not one customer.

    Vectorized: the target item of a (customer[, brand]) group is its highest-priced positive main line (first one on
    a tie). Adding a non-negative accessory amount can only raise that line, so the target never changes while the
    accessories are added, and every accessory of the group can be summed onto it in one step.
    """
    if "CUSTOMER_NAME" not in df.columns or "LONG_DESCRIPTION" not in df.columns:
        return df

    desc_clean = df["LONG_DESCRIPTION"].fillna("").astype(str).str.upper()
    is_accessory = desc_clean.str.contains("ADAPTER|ADAPTOR|ACCESSORY|CABLES|CABLE|POUCH|CHARGER|SOCKET", regex=True, na=False)
    if not is_accessory.any():
        return df

    accessories_df = df[is_accessory]
    main_df = df[~is_accessory].copy()
    use_brand = ROLLUP_SAME_BRAND_ONLY and "BRAND" in main_df.columns

    # --- accessories that may be rolled up
    acc_cust = accessories_df["CUSTOMER_NAME"].tolist()
    acc_val = accessories_df[price_col] if price_col in accessories_df.columns else pd.Series(0, index=accessories_df.index)
    acc_val_list = acc_val.tolist()
    acc_brand = (
        [str(b or "").upper() for b in accessories_df["BRAND"].tolist()] if "BRAND" in accessories_df.columns
        else [""] * len(accessories_df)
    )
    eligible = []
    for pos_i, (cust, val) in enumerate(zip(acc_cust, acc_val_list)):
        if not cust or cust == "NAN" or pd.isna(val) or val < 0:
            continue
        if str(cust).strip().upper() in IGNORED_CUSTOMER_NAMES:
            continue
        eligible.append(pos_i)
    if not eligible:
        return df

    # --- target main line per group (positions in main_df)
    main_price = pd.to_numeric(main_df[price_col], errors="coerce").to_numpy(dtype=float)
    pos_rows = np.flatnonzero(main_price > 0)
    cust_arr = main_df["CUSTOMER_NAME"].to_numpy(dtype=object)[pos_rows]
    cand = pd.DataFrame({"C": cust_arr, "P": main_price[pos_rows], "POS": pos_rows})
    group_cols = ["C"]
    if use_brand:
        cand["B"] = main_df["BRAND"].fillna("").astype(str).str.upper().to_numpy(dtype=object)[pos_rows]
        group_cols.append("B")
    # highest price first; a stable sort keeps the first row of a tie first (what idxmax returns)
    cand = cand.sort_values("P", ascending=False, kind="stable").drop_duplicates(subset=group_cols, keep="first")
    if use_brand:
        key_to_pos = {(c, b): p for c, b, p in zip(cand["C"], cand["B"], cand["POS"])}
    else:
        key_to_pos = dict(zip(cand["C"], cand["POS"]))

    # add the accessories one by one, in file order (same floating-point result as the original loop)
    prices = main_df[price_col].to_numpy(dtype=float, copy=True)
    touched = set()
    drop_acc_positions = []
    for pos_i in eligible:
        key = (acc_cust[pos_i], acc_brand[pos_i]) if use_brand else acc_cust[pos_i]
        tgt = key_to_pos.get(key)
        if tgt is None:
            continue
        prices[tgt] += acc_val_list[pos_i]
        touched.add(tgt)
        drop_acc_positions.append(pos_i)

    if not drop_acc_positions:
        return df

    col_pos = main_df.columns.get_loc(price_col)
    idx = np.fromiter(touched, dtype=np.int64)
    main_df.iloc[idx, col_pos] = prices[idx]

    keep_mask = np.ones(len(accessories_df), dtype=bool)
    keep_mask[drop_acc_positions] = False
    kept_accessories = accessories_df[keep_mask]
    df_rolled = pd.concat([main_df, kept_accessories])
    return df_rolled.reset_index(drop=True)

# =========================================================
# UNIT TYPE: Main Unit / Accessory / N/A
# =========================================================
# Same product lines as the PRODUCT_TAG below (EcoFlow, Insta360, Oura). A named line is a Main Unit
# (EcoFlow Solar Panel and OURA ACCESSORIES are Accessories). The "Others" buckets and every other brand are decided
# by the keywords below; a line with no accessory keyword is a Main Unit. "GB" is NOT a memory-card signal
# (Insta360 Go 3S cameras carry it), cards are recognised by name (MEMORY CARD, MICROSD, SDXC...).

RE_UNIT_POWER_BANK = re.compile(r"POWER ?BANK|POWEBANK|\d\s?MAH\b")   # a power bank is a product on its own

RE_UNIT_ACCESSORY = re.compile("|".join([
    r"CABLE", r"CHARGER", r"CAHRGER", r"CHARGING (?:PAD|DOCK|STAND)", r"ADAPTER", r"ADAPTOR", r"\bHUB\b",
    r"CARD ?READER", r"\bACCESSORY\b",
    r"BATTERY", r"EXTRA BATTERY","CAMPING LIGHT","HAND FAN","CAMPING TRAILER",
    r"SCREEN PROTECTOR", r"TEMPERED GLASS", r"RING PROTECTOR", r"LENS GUARD","PRINTER","WIDE LENS",
    r"(?:ULTRA WIDE|CLOSE-UP|REPLACEMENT|EXTRA) LENS", r"LENS KIT",
    r"MEMORY CARD", r"MICRO ?SD", r"SDXC", r"SDHC", r"SD CARD",
    r"SELFIE (?:STICK|SCREEN)", r"TRIPOD", r"\bGRIP\b", r"MOUNT", r"CLAMP", r"BRACKET", r"HOLDER", r"\bSTAND\b",
    r"CAR BR", r"LANYARD", r"(?<!CHARGING )CASE\b", r"COVER", r"SLEEVE", r"FOLIO",
    r"WATCH BAND", r"SOFTWEAVE BAND", r"\bSTRAP\b", r"STYLUS", r"PAGE TURNER", r"\bREMOTE\b",
    r"\bFILM\b", r"PHOTO PAPER", r"CARTRIDGE", r"LEATHER KIT", r"HARDWIRE KIT", r"MOTORCYCLE KIT",
    r"TRANSMITTER", r"TRANSCEIVER", r"UMBRELLA",
    r"SIZING KIT", r"FILTER", r"LENS CAP", r"CINEMATIC LENS", r"\bHANDLE\b", r"PENDANT", r"\bHOOD\b",
    r"THROWPOD", r"DIVE BUDDY", r"VIEWFINDER",
    r"\bTO USB", r"USB-?[AC] TO", r"\bTO (?:LIGHTNING|MICRO)",   # cables named by their ends
    r"\bCB-?[A-Z0-9]{2,}", r"\bPA-[A-Z0-9]+",                    # Aukey / Havit model codes: CB = cable, PA = wall charger
]))

# For lines that already belong to a named product line (Delta, River, a camera bundle...) only these strong
# signals turn them into an Accessory (an Extra Battery is tagged "Delta Series" by PRODUCT_TAG, but is an accessory).
RE_UNIT_NAMED_LINE_ACCESSORY = re.compile(
    r"EXTRA BATTERY|ULTRA BATTERY|\bBAG\b|CABLE|CHARGER|ADAPTER|ADAPTOR|SCREEN PROTECTOR|LENS GUARD|MEMORY CARD|SELFIE STICK"
)


# --- Product tag (ported from the Cadence cleaner's PRODUCT_TAG) ---
# One tag per line for the four brands Cadence tags (Raptor, EcoFlow, Insta360, Oura); every other brand is left blank.
# classify_unit_type reads these same functions (see _named_product_line), so a line's tag and its Main Unit / Accessory
# call cannot drift apart.
EF_TAG_DEFAULT = "EF Others"
I360_TAG_DEFAULT = "I360 Others"
RAPTOR_TAG_DEFAULT = "RAPTOR OTHERS"
RINGCONN_TAG_DEFAULT = "RINGCONN OTHERS"
OURA_TAG_DEFAULT = "OURA OTHERS"

# An Insta360 line is tagged to a camera only when its description marks it as a bundle / edition / memory size.
# "STANDARD" is NOT in the Cadence cleaner's version; it was already part of this file's unit-type rule, so both now agree.
I360_BUNDLE_TERMS = ("BUNDLE", "EDITION", "GB", "STANDARD")


def create_raptor_tag(desc: str) -> str:
    if any(k in desc for k in ["TOOLBOX", "TOOL BOX"]):
        return "TOOLBOX"
    elif "COOLER" in desc:
        return "COOLERS"
    elif any(k in desc for k in ["DRINKWARE", "BOTTLE", "MUG", "TUMBLER", "FLASK", "CUP"]):
        return "DRINKWARE"
    elif any(k in desc for k in ["APPAREL", "SHIRT", "HOODIE", "HAT", "CAP", "TEE", "JACKET", "POLO", "SHORTS", "PANTS"]):
        return "APPAREL"
    elif any(k in desc for k in ["FOODWARE", "LUNCH", "CUTLERY", "PLATE", "BOWL", "SPORK", "MESS KIT"]):
        return "FOODWARE"
    elif any(k in desc for k in ["CAMPING", "OUTING", "TENT", "CHAIR", "TABLE", "LANTERN", "HAMMOCK"]):
        return "OUTING"
    elif any(k in desc for k in ["CASE", "LITE", "EXTREME", "CARRY"]):
        return "HARDWARE"
    elif any(k in desc for k in ["BAG", "BACKPACK", "POUCH", "SLING", "DUFFLE", "PACK", "CARRY", "SACK"]):
        return "BAGS"
    elif any(k in desc for k in ["STORAGE", "BOX", "CONTAINER", "BIN"]):
        return "STORAGES"
    elif any(k in desc for k in ["VOYAGER"]):
        return "LUGGAGE"
    return RAPTOR_TAG_DEFAULT


def create_ef_tag(desc: str) -> str:
    accessory_terms = ["CABLE", "CABLES", "ADAPTOR", "ADAPTORS", "ADAPTER", "ADAPTERS", "FLASHLIGHT", "FLASHLIGHTS"]
    if any(term in desc for term in accessory_terms):
        return EF_TAG_DEFAULT
    if "SOLAR" in desc:
        return "Solar Panel"
    elif "DELTA" in desc:
        return "Delta Series"
    elif "RIVER" in desc:
        return "River Series"
    return EF_TAG_DEFAULT

def create_ringconn_tag(desc: str) -> str:
    if any(k in desc for k in ["CHARGER", "PROTECTOR", "SIZING KIT", "SIZING", "ACCESSORY", "ACCESSORIES"]):
        return "RINGCONN ACCESSORIES"
    elif any(k in desc for k in ["GEN 2 AIR", "GEN2AIR"]):
        return "RINGCONN GEN 2 AIR"
    elif any(k in desc for k in ["GEN 2", "GEN2"]):
        return "RINGCONN GEN 2"
    elif any(k in desc for k in ["GEN 3", "GEN3"]):
        return "RINGCONN GEN 3"
    return RINGCONN_TAG_DEFAULT

def create_i360_tag(desc: str) -> str:
    if not any(t in desc for t in I360_BUNDLE_TERMS):
        return I360_TAG_DEFAULT
    if "ACE PRO 2" in desc:
        return "Ace Pro 2"
    elif "GO ULTRA" in desc:
        return "Go Ultra"
    elif "GO 3S" in desc:
        return "Go 3s"
    elif "LUNA" in desc:
        return "Luna"
    elif "X5" in desc:
        return "X5"
    elif "X6" in desc:
        return "X6"
    elif "X4 AIR" in desc:
        return "X4 Air"
    return I360_TAG_DEFAULT


def create_oura_tag(desc: str) -> str:
    if any(k in desc for k in ["CHARGER", "PROTECTOR", "SIZING KIT", "SIZING", "ACCESSORY", "ACCESSORIES"]):
        return "OURA ACCESSORIES"
    elif any(k in desc for k in ["RING 4", "RING4"]):
        return "OURA RING 4"
    elif any(k in desc for k in ["RING 5", "RING5"]):
        return "OURA RING 5"
    return OURA_TAG_DEFAULT


def resolve_product_tag(brand: Any, long_description: Any) -> Optional[str]:
    """The Cadence PRODUCT_TAG for one line (from BRAND + LONG_DESCRIPTION); None for a brand that is not tagged."""
    brand_up = " ".join(str(brand or "").split()).upper()
    desc_up = " ".join(str(long_description or "").split()).upper()
    if brand_up == "RAPTOR":
        return create_raptor_tag(desc_up)
    if brand_up == "ECOFLOW":
        return create_ef_tag(desc_up)
    if brand_up == "INSTA360":
        return create_i360_tag(desc_up)
    if brand_up == "OURA":
        return create_oura_tag(desc_up)
    if brand_up == "RINGCONN":
        return create_ringconn_tag(desc_up)
    return None


def _named_product_line(brand_up: str, desc_up: str) -> Optional[str]:
    """The product line behind a line's PRODUCT_TAG; None for an 'Others' bucket or a brand without tags."""
    tag = resolve_product_tag(brand_up, desc_up)
    if brand_up == "ECOFLOW":
        if tag == "Solar Panel":
            return "SOLAR PANEL"
        return "POWER STATION" if tag in ("Delta Series", "River Series") else None
    if brand_up == "INSTA360":
        return "CAMERA LINE" if tag not in (None, I360_TAG_DEFAULT) else None
    if brand_up == "OURA":
        if tag == "OURA ACCESSORIES":
            return "OURA ACCESSORIES"
        return "OURA RING" if tag in ("OURA RING 4", "OURA RING 5") else None
    if brand_up == "RINGCONN":
        if tag == "RINGCONN ACCESSORIES":
            return "RINGCONN ACCESSORIES"
        return "RINGCONN RING" if tag in ("RINGCONN GEN 2", "RINGCONN GEN 2 AIR", "RINGCONN GEN 3") else None
    return None


def classify_unit_type(brand: Any, long_description: Any) -> str:
    """Main Unit / Accessory / N/A for one line, from BRAND and LONG_DESCRIPTION."""
    brand_up = " ".join(str(brand or "").split()).upper()
    desc_up = " ".join(str(long_description or "").split()).upper()
    overrides = {" ".join(k.split()).upper(): v for k, v in UNIT_TYPE_OVERRIDES.items()}
    if desc_up in overrides:
        return overrides[desc_up]
    if brand_up in UNIT_TYPE_BRAND_RULES:
        return UNIT_TYPE_BRAND_RULES[brand_up]
    if brand_up == "RAPTOR":
        return UNIT_ACCESSORY if re.search(r"\bACCESSORY\b", desc_up) else UNIT_MAIN
    if not desc_up or desc_up == "STORE CREDIT":
        return UNIT_NA

    line = _named_product_line(brand_up, desc_up)
    if line in ("OURA ACCESSORIES", "RINGCONN ACCESSORIES"):
        return UNIT_ACCESSORY
    if line == "SOLAR PANEL":      # a panel is an Accessory, unless it is sold inside a power-station bundle
        return UNIT_MAIN if re.search(r"DELTA|RIVER|BUNDLE", desc_up) else UNIT_ACCESSORY
    if line is not None:
        return UNIT_ACCESSORY if RE_UNIT_NAMED_LINE_ACCESSORY.search(desc_up) else UNIT_MAIN
    if RE_UNIT_POWER_BANK.search(desc_up) and "BATTERY" not in desc_up:
        return UNIT_MAIN
    return UNIT_ACCESSORY if RE_UNIT_ACCESSORY.search(desc_up) else UNIT_MAIN


def add_unit_type(df: pd.DataFrame) -> pd.DataFrame:
    """Adds the UNIT_TYPE column (each distinct brand + description is classified once)."""
    brands = df["BRAND"].fillna("").astype(str) if "BRAND" in df.columns else pd.Series("", index=df.index)
    descs = df["LONG_DESCRIPTION"].fillna("").astype(str)
    cache: dict = {}
    values = []
    for key in zip(brands, descs):
        if key not in cache:
            cache[key] = classify_unit_type(*key)
        values.append(cache[key])
    df["UNIT_TYPE"] = values
    return df


def add_product_tag(df: pd.DataFrame) -> pd.DataFrame:
    """Adds the PRODUCT_TAG column (each distinct brand + description is tagged once)."""
    brands = df["BRAND"].fillna("").astype(str) if "BRAND" in df.columns else pd.Series("", index=df.index)
    descs = df["LONG_DESCRIPTION"].fillna("").astype(str)
    cache: dict = {}
    values = []
    for key in zip(brands, descs):
        if key not in cache:
            cache[key] = resolve_product_tag(*key)
        values.append(cache[key])
    df["PRODUCT_TAG"] = values
    return df


def remove_negative_daily_stores(df: pd.DataFrame, audit_log: list) -> pd.DataFrame:
    """Removes every row of a store-day whose total is negative (Brand Performance rule; see REMOVE_NEGATIVE_STORE_DAYS)."""
    if not all(col in df.columns for col in ["STORE_NAME", "RCPT_DATE", "EXT_PRICE_W_TAX"]):
        return df
    daily_totals = df.groupby(["STORE_NAME", "RCPT_DATE"], dropna=False)["EXT_PRICE_W_TAX"].sum()
    negative_store_dates = daily_totals[daily_totals < 0].index
    if len(negative_store_dates) > 0:
        mask = df.set_index(["STORE_NAME", "RCPT_DATE"]).index.isin(negative_store_dates)
        removed_df = df[mask].copy()
        removed_df["REMOVAL_REASON"] = "Negative Daily Store Total Balance"
        audit_log.append(removed_df)
        df = df[~mask].reset_index(drop=True)
    return df


# =========================================================
# EXCLUDED STORES, RUN SUMMARY
# =========================================================

# Store Credit lines are not sales (a voucher being issued or redeemed, not merchandise), so they are removed up front
# and listed in the "Removal Audit Log". A line is Store Credit when its BRAND is "Store Credit", or its
# LONG_DESCRIPTION / DESCRIPTION_1 starts with "Store Credit" (ignoring case, extra spaces, "-" / "_" and a plural "s").
# This must run BEFORE brand masking: a "ZZ" brand store-credit line would otherwise be renamed to "Store".
RE_STORE_CREDIT = r"STORE[\s_\-]*CREDITS?"


def remove_store_credits(df: pd.DataFrame, audit_log: list) -> pd.DataFrame:
    """Removes Store Credit lines (see RE_STORE_CREDIT) and logs them in the audit sheet, before interest, pairing and roll-up."""
    def squash(col: str) -> pd.Series:
        if col not in df.columns:
            return pd.Series("", index=df.index)
        return df[col].fillna("").astype(str).str.replace(r"\s+", " ", regex=True).str.strip().str.upper()

    mask = squash("BRAND").str.fullmatch(RE_STORE_CREDIT)
    for col in ("LONG_DESCRIPTION", "DESCRIPTION_1"):
        mask |= squash(col).str.match(rf"^{RE_STORE_CREDIT}\b")
    if not mask.any():
        return df
    removed_rows = df[mask].copy()
    if "RCPT_DATE" in removed_rows.columns:     # same parsed date the main sheet shows, even when called before date parsing
        removed_rows["RCPT_DATE"] = pd.to_datetime([parse_date_value(v) for v in removed_rows["RCPT_DATE"]], errors="coerce")
    removed_rows["REMOVAL_REASON"] = "Store Credit"
    audit_log.append(removed_rows)
    return df[~mask].reset_index(drop=True)


def remove_excluded_stores(df: pd.DataFrame, audit_log: list) -> pd.DataFrame:
    """Removes every row whose STORE_NAME is an excluded store (see EXCLUDED_STORES) and logs those rows."""
    if "STORE_NAME" not in df.columns:
        return df
    excluded_keys = [re.sub(r"[^A-Z0-9]+", "", name.upper()) for name in EXCLUDED_STORES]
    keys = df["STORE_NAME"].map(lambda v: re.sub(r"[^A-Z0-9]+", "", v.upper()) if isinstance(v, str) else "")
    mask = keys.map(lambda k: any(x in k for x in excluded_keys))
    if not mask.any():
        return df
    removed_df = df[mask].copy()
    if "RCPT_DATE" in removed_df.columns:
        removed_df["RCPT_DATE"] = pd.to_datetime([parse_date_value(v) for v in removed_df["RCPT_DATE"]], errors="coerce")
    removed_df["REMOVAL_REASON"] = "Allocation Warehouse Store"
    audit_log.append(removed_df)
    return df[~mask].copy().reset_index(drop=True)


# ======================================================================
# Date modes: MoM (two date ranges, one per month) and WoW (7-day weeks counted from the first start date)
# ======================================================================
def _option_date(value) -> Optional[pd.Timestamp]:
    """A date typed in the app (ISO 'YYYY-MM-DD', or anything pandas reads) as a midnight Timestamp, or None when blank."""
    if value is None or (isinstance(value, str) and not value.strip()):
        return None
    ts = pd.to_datetime(value, errors="coerce")
    if pd.isna(ts):
        raise ValueError(f"Date not understood: {value!r}")
    return pd.Timestamp(ts).normalize()


def resolve_date_selection(options, dates: pd.Series) -> Optional[dict]:
    """
    Turns the app's options into a ready selection, or None when no dates were chosen (the whole file is cleaned as before).
      MoM: options = {"mode": "mom", "ranges": [(start, end), (start, end)]}     -> rows outside both ranges are dropped
      WoW: options = {"mode": "wow", "start": start, "end": end}                 -> rows outside start..end are dropped;
           a blank end runs to the latest date in the file, a blank start to the earliest.
    """
    if not options:
        return None
    mode = str(options.get("mode") or "").lower()
    valid = dates.dropna()
    if mode == "mom":
        ranges = []
        for pair in options.get("ranges") or []:
            start, end = _option_date(pair[0]), _option_date(pair[1])
            if start is None and end is None:
                continue
            if start is None or end is None:
                raise ValueError("MoM Mode: each date range needs both a start and an end date.")
            if end < start:
                raise ValueError(f"MoM Mode: the range {start:%m/%d/%Y} - {end:%m/%d/%Y} ends before it starts.")
            ranges.append((start, end))
        if not ranges:
            return None
        label = "MoM: " + " and ".join(f"{a:%m/%d/%Y}-{b:%m/%d/%Y}" for a, b in ranges)
        return {"mode": "mom", "ranges": ranges, "label": label, "suffix": "MoM"}
    if mode == "wow":
        start, end = _option_date(options.get("start")), _option_date(options.get("end"))
        if start is None and end is None:
            return None
        if valid.empty:
            raise ValueError("WoW Mode: the file has no valid dates to count weeks from.")
        start = start if start is not None else valid.min().normalize()
        end = end if end is not None else valid.max().normalize()
        if end < start:
            raise ValueError(f"WoW Mode: the end date {end:%m/%d/%Y} is before the start date {start:%m/%d/%Y}.")
        label = f"WoW: weeks from {start:%m/%d/%Y} to {end:%m/%d/%Y}"
        return {"mode": "wow", "start": start, "end": end, "label": label, "suffix": "WoW"}
    return None


def selection_mask(dates: pd.Series, selection: dict) -> pd.Series:
    """True for rows inside the selected range(s). Rows with no valid date are never inside."""
    day = dates.dt.normalize()
    if selection["mode"] == "mom":
        mask = pd.Series(False, index=dates.index)
        for start, end in selection["ranges"]:
            mask |= (day >= start) & (day <= end)
        return mask
    return (day >= selection["start"]) & (day <= selection["end"])


def range_label(start: pd.Timestamp, end: pd.Timestamp) -> str:
    """'Dec 1-18' for a range inside one month, 'Nov 25-Dec 8' across two months, 'Dec 1' for a single day.
    A range that crosses a year gets the years: 'Dec 28 2026-Jan 3 2027'."""
    a, b = MONTH_ABBR[start.month - 1], MONTH_ABBR[end.month - 1]
    if start == end:
        return f"{a} {start.day}"
    if start.year != end.year:
        return f"{a} {start.day} {start.year}-{b} {end.day} {end.year}"
    if start.month == end.month:
        return f"{a} {start.day}-{end.day}"
    return f"{a} {start.day}-{b} {end.day}"


def mom_range_labels(dates: pd.Series, ranges) -> pd.Series:
    """Each row gets the label of the selected range its date falls in (the first one, if ranges overlap).
    Rows outside every range get no label (they are dropped at the end anyway)."""
    day = dates.dt.normalize()
    labels = pd.Series([None] * len(dates), index=dates.index, dtype=object)
    for start, end in ranges:
        inside = (day >= start) & (day <= end) & labels.isna()
        labels[inside] = range_label(start, end)
    return labels


def wow_week_labels(dates: pd.Series, start: pd.Timestamp) -> pd.Series:
    """
    'Nov W1' style tags. Week 1 begins on the selected start date and every 7 days starts the next week.
    A week is named for the month its first day falls in, and its number counts the weeks that started in that month
    (so Oct 27 - Nov 2 is 'Oct W1' and the following week, from Nov 3, is 'Nov W1'). The last, shorter block gets its own number.
    """
    day = dates.dt.normalize()
    block = ((day - start).dt.days // 7).where(day >= start)
    labels = {}
    seen = {}
    for b in sorted(int(x) for x in block.dropna().unique()):
        week_start = start + pd.Timedelta(days=7 * b)
        key = (week_start.year, week_start.month)
        seen[key] = seen.get(key, 0) + 1
        labels[b] = f"{MONTH_ABBR[week_start.month - 1]} W{seen[key]}"
    return block.map(lambda b: labels.get(int(b)) if pd.notna(b) else None)



def _build_run_stats(rows_in, rows_out, audit_df, unmapped_stores, accessory_rows_merged):
    """Small summary dict returned to the app so it can show what the run actually did."""
    removed, pairs, interest_unapplied, interest_mismatch = [], 0, 0, 0
    if audit_df is not None and "REMOVAL_REASON" in audit_df.columns:
        reasons = audit_df["REMOVAL_REASON"].fillna("").astype(str)
        is_pair = reasons.str.startswith("Customer-Level Matched")
        if is_pair.any():
            removed.append(("Matched sale/return rows", int(is_pair.sum())))
            if "PAIR_ID" in audit_df.columns:
                pairs = int(audit_df.loc[is_pair, "PAIR_ID"].nunique())
        for reason, count in reasons[~is_pair].value_counts().items():
            if reason:
                removed.append((str(reason), int(count)))
        if "INTEREST_CHECK" in audit_df.columns:
            check = audit_df["INTEREST_CHECK"].fillna("").astype(str)
            interest_unapplied = int((check == "NOT APPLIED").sum())
            interest_mismatch = int((check == "MISMATCH").sum())
    if accessory_rows_merged > 0:
        removed.append(("Accessory lines rolled into main item", int(accessory_rows_merged)))
    return {
        "rows_in": int(rows_in), "rows_out": int(rows_out), "removed": removed, "pairs": pairs,
        "unmapped_stores": list(unmapped_stores),
        "interest_unapplied": interest_unapplied, "interest_mismatch": interest_mismatch,
    }


def date_range_label(dates):
    """'MM-DD-YYYY_MM-DD-YYYY' from the earliest and latest valid date, or None when there are no dates."""
    ts = pd.to_datetime(pd.Series(dates), errors="coerce").dropna()
    if ts.empty:
        return None
    return f"{ts.min():%m-%d-%Y}_{ts.max():%m-%d-%Y}"


# =========================================================
# MAIN PROCESSOR
# =========================================================

def _read_input(input_path: Path) -> dict:
    if input_path.suffix.lower() in [".xls", ".xlsx", ".xlsm"]:
        # openpyxl reads .xlsx/.xlsm only; an old .xls needs pandas' default (xlrd) engine
        engine = "openpyxl" if input_path.suffix.lower() in (".xlsx", ".xlsm") else None
        return pd.read_excel(input_path, sheet_name=None, header=None, dtype=object, engine=engine,
                             keep_default_na=False, na_values=[""])
    import csv
    with open(input_path, newline="", encoding="utf-8-sig", errors="replace") as f:
        rows = list(csv.reader(f))
    width = max((len(r) for r in rows), default=0)
    padded = [r + [""] * (width - len(r)) for r in rows]
    return {"csv": pd.DataFrame(padded, dtype=object)}


def _fit_widths(ws, max_width: int = 46) -> None:
    """Column widths from the header and the first rows, so the sheet is readable without resizing."""
    for col_idx in range(1, ws.max_column + 1):
        longest = 0
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 200), min_col=col_idx, max_col=col_idx):
            value = row[0].value
            if value is not None:
                longest = max(longest, len(str(value)))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(longest + 2, 10), max_width)


def _format_sheet(ws, table_name, style) -> None:
    """Table, frozen header, widths and date format for one freshly written sheet."""
    if ws.max_row < 2:                      # a table needs at least one data row to open cleanly in Excel
        return
    table = Table(displayName=table_name, ref=f"A1:{get_column_letter(ws.max_column)}{ws.max_row}")
    table.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=True)
    ws.add_table(table)
    ws.freeze_panes = "A2"
    _fit_widths(ws)
    format_date_columns(ws)


def process_brand_model(input_file_path: str, progress=None, options=None, return_frame=False) -> tuple[int, str, dict]:
    input_path = Path(input_file_path)
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found:\n{input_path}")

    audit_log: list = []
    mask_log: list = []
    say = progress or (lambda _msg: None)   # stage messages shown live in the app

    say("Reading file…")
    frames = _read_input(input_path)

    say("Detecting header and columns…")
    prepared = [prepare_sheet(raw) for raw in frames.values()]
    prepared = [p for p in prepared if p is not None]
    if not prepared:
        raise ValueError("No valid header row found in the sales export file.")
    df = pd.concat(prepared, ignore_index=True) if len(prepared) > 1 else prepared[0]

    data_cols = [c for c in df.columns if not c.startswith("UNNAMED_") and c != "SOURCE_ROW"]
    for col in data_cols:
        df[col] = df[col].map(clean_cell)
    df = df.dropna(how="all", subset=data_cols).reset_index(drop=True)
    df = df.loc[:, [c for c in df.columns if not c.startswith("UNNAMED_")]]
    rows_in = len(df)

    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise KeyError(f"Missing required column(s): {missing}. Check that the file is the sales export with the standard columns.")

    df = df.drop(columns=[c for c in COLUMNS_TO_REMOVE if c in df.columns])
    df.insert(0, "_SEQ", range(len(df)))        # original order, restored at the end

    # Numbers first, so price comparisons below never meet text
    for col in NUMERIC_COLUMNS:
        stripped = df[col].map(lambda v: v.replace(",", "").strip() if isinstance(v, str) else v)
        df[col] = pd.to_numeric(stripped, errors="coerce").fillna(0)

    # Dates next, before any step can copy rows into the audit log, so audit rows show the same parsed date as the main sheet
    say("Parsing dates…")
    df["RCPT_DATE"] = pd.to_datetime([parse_date_value(v) for v in df["RCPT_DATE"]], errors="coerce")
    selection = resolve_date_selection(options, df["RCPT_DATE"])   # None = no dates chosen: the whole file, as before
    if selection:
        say(f"Date selection — {selection['label']}")

    say("Removing Allocation Warehouse store…")
    df = remove_excluded_stores(df, audit_log)

    if REMOVE_STORE_CREDITS:
        say("Removing Store Credit lines…")
        df = remove_store_credits(df, audit_log)

    say("Masking store names…")
    unmapped_stores = standardize_store_names(df, mask_log)
    df.insert(1, "CHANNEL", df["STORE_NAME"].map(channel_of))
    df.insert(2, "STORE_TYPE", df["STORE_NAME"].map(store_type_of))
    df.insert(3, "SALES_DIVISION", df["STORE_NAME"].map(SALES_DIVISION_BY_STORE))

    say("Standardizing customers…")
    df = fuzzy_normalize_customers(df, "CUSTOMER_NAME")

    say("Masking brands…")
    df = clean_special_brands(df, audit_log, mask_log)
    df = unify_brand_spelling(df, mask_log)
    model_derived = "MODEL" not in df.columns
    if model_derived:
        say("No MODEL column in the file: deriving MODEL from LONG_DESCRIPTION…")
        df["MODEL"] = [derive_model(b, d) for b, d in zip(df["BRAND"], df["LONG_DESCRIPTION"])]
    df["MODEL"] = df["MODEL"].map(clean_model)
    if model_derived:
        df = apply_model_families(df, mask_log)
    df = apply_model_overrides(df, mask_log)
    blank_models = int(df["MODEL"].isna().sum())
    if "TAG" in df.columns:
        df["TAG"] = df["TAG"].map(canonical_tag)

    dates = df["RCPT_DATE"]
    mode = selection["mode"] if selection else "regular"
    pos = df.columns.get_loc("RCPT_DATE") + 1
    month_no = dates.dt.month.astype("Int64")
    if mode == "mom":
        # MoM: DATE_RANGE ('Dec 1-18', from the selected ranges) replaces MONTH_NAME; no WEEK_NO, no QUARTER_YEAR
        df.insert(pos, "DATE_RANGE", mom_range_labels(dates, selection["ranges"]))
        df.insert(pos + 1, "MONTH_NO", month_no)
    elif mode == "wow":
        # WoW: only WEEK_NO ('Nov W1' style, counted from the first start date); no month or quarter columns
        df.insert(pos, "WEEK_NO", wow_week_labels(dates, selection["start"]))
    else:
        month_name = month_no.map(lambda m: MONTH_ABBR[int(m) - 1] if pd.notna(m) else None)
        iso_weeks = dates.dt.isocalendar().week
        week_no = pd.Series([f"W{int(w):02d}" if pd.notna(w) else None for w in iso_weeks], index=df.index)
        quarter_year = pd.Series([f"Q{d.quarter} {d.year}" if pd.notna(d) else None for d in dates], index=df.index)
        df.insert(pos, "MONTH_NAME", month_name)
        df.insert(pos + 1, "MONTH_NO", month_no)
        df.insert(pos + 2, "WEEK_NO", week_no)
        df.insert(pos + 3, "QUARTER_YEAR", quarter_year)

    for col in TEXT_ID_COLUMNS:
        if col in df.columns:
            df[col] = df[col].map(to_text_id)
    if "ASSOCIATE" in df.columns:
        df["ASSOCIATE"] = df["ASSOCIATE"].map(clean_associate)

    say("Applying interest lines…")
    df = apply_interest_lines(df, audit_log)

    say("Matching sale/return pairs…")
    df = remove_customer_sale_return_pairs(df, audit_log, "EXT_PRICE_W_TAX")

    say("Removing orphaned returns…")
    df = remove_orphaned_returns(df, audit_log, "EXT_PRICE_W_TAX")

    # Accessories are rolled up AFTER pairing, so split baskets are still matchable line by line
    # and leftover (genuine) returns are not swallowed into a sale.
    say("Rolling up accessories…")
    rows_before_rollup = len(df)
    df = roll_up_accessories(df, "EXT_PRICE_W_TAX")
    accessory_rows_merged = rows_before_rollup - len(df)

    say("Removing ZZ Paper Bag lines…")
    df = remove_zz_paper_bags(df, audit_log)

    zero_price_mask = df["EXT_PRICE_W_TAX"].fillna(0) == 0
    if zero_price_mask.any():
        zero_df = df[zero_price_mask].copy()
        zero_df["REMOVAL_REASON"] = "Zero Sale Amount / Price"
        audit_log.append(zero_df)
        df = df[~zero_price_mask].copy()

    if REMOVE_NEGATIVE_STORE_DAYS:
        say("Checking daily store totals…")
        df = remove_negative_daily_stores(df.reset_index(drop=True), audit_log)

    say("Assigning unit types and product tags…")
    df = add_unit_type(df)
    df = add_product_tag(df)

    df = df.sort_values("_SEQ", kind="stable").reset_index(drop=True)

    # Applied last so that sale/return pairs and interest lines were matched on the whole file first.
    rows_outside_selection = 0
    if selection:
        say("Applying the date selection…")
        inside = selection_mask(df["RCPT_DATE"], selection)
        rows_outside_selection = int((~inside).sum())
        df = df[inside].reset_index(drop=True)

    # ---- the trimmed output: only OUTPUT_COLUMNS ----
    trimmed = df[[c for c in OUTPUT_COLUMNS if c in df.columns]].copy()

    if return_frame:        # Daily Sale Analyzer: same cleaning, no workbook written
        return trimmed

    say("Writing Excel file…")
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    yesterday_date = (datetime.datetime.now() - datetime.timedelta(days=1)).strftime("%Y-%m-%d")
    file_range = date_range_label(trimmed["RCPT_DATE"]) if "RCPT_DATE" in trimmed.columns else None
    base_filename = f"cleaned_brand_model_{file_range or yesterday_date}" + (f"_{selection['suffix']}" if selection else "")
    output_file = OUTPUT_DIR / f"{base_filename}.xlsx"
    counter = 1
    while output_file.exists():
        output_file = OUTPUT_DIR / f"{base_filename} ({counter}).xlsx"
        counter += 1

    audit_df = None
    if audit_log:
        audit_df = pd.concat(audit_log, ignore_index=True)
        front = ["REMOVAL_REASON"] + [c for c in ("PAIR_ID", "PAIR_DATE_SPAN_DAYS") if c in audit_df.columns]
        for c in ("PAIR_ID", "PAIR_DATE_SPAN_DAYS"):
            if c in audit_df.columns:
                audit_df[c] = audit_df[c].astype("Int64")
        rest = [c for c in audit_df.columns if c not in front and c not in ("_SEQ", "SOURCE_ROW")]
        audit_df = audit_df[front + [c for c in ("SOURCE_ROW",) if c in audit_df.columns] + rest]
        if "RCPT_DATE" in audit_df.columns:
            audit_df["RCPT_DATE"] = pd.to_datetime(audit_df["RCPT_DATE"], errors="coerce")

    masking_df = (pd.DataFrame(mask_log, columns=["TYPE", "RULE", "ORIGINAL", "RESULT", "ROWS"])
                  .sort_values(["TYPE", "RULE", "ROWS"], ascending=[True, True, False]).reset_index(drop=True))

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        dates_for_excel(trimmed).to_excel(writer, sheet_name="Brand-Model Data", index=False)
        if audit_df is not None:
            dates_for_excel(audit_df).to_excel(writer, sheet_name="Removal Audit Log", index=False)
        else:
            pd.DataFrame(columns=["REMOVAL_REASON", "NOTE"]).to_excel(writer, sheet_name="Removal Audit Log", index=False)
        if len(masking_df):
            masking_df.to_excel(writer, sheet_name="Masking Summary", index=False)
        else:
            pd.DataFrame(columns=["TYPE", "RULE", "ORIGINAL", "RESULT", "ROWS"]).to_excel(writer, sheet_name="Masking Summary", index=False)

        # Format the sheets in place while the workbook is still open: no second load and no second save of the file.
        say("Formatting workbook…")
        for sheet, table_name, style in (("Brand-Model Data", "BrandModelTable", "TableStyleMedium2"),
                                         ("Removal Audit Log", "RemovalAuditTable", "TableStyleMedium7"),
                                         ("Masking Summary", "MaskingSummaryTable", "TableStyleMedium4")):
            _format_sheet(writer.sheets[sheet], table_name, style)
        say("Saving workbook…")

    stats = _build_run_stats(rows_in, len(trimmed), audit_df, unmapped_stores, accessory_rows_merged)
    if selection:
        stats["removed"].append(("Outside the selected dates", rows_outside_selection))
        stats["date_selection"] = selection["label"]
    stats["blank_models"] = blank_models
    stats["model_derived"] = model_derived
    stats["brand_renames"] = int(masking_df.loc[masking_df["TYPE"] == "Brand", "ROWS"].sum()) if len(masking_df) else 0
    return len(trimmed), str(output_file), stats