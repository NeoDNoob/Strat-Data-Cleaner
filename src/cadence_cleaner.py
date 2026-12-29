import pandas as pd
from pathlib import Path
import datetime
import os
import openpyxl
import numpy as np
import re
import difflib
import math
from itertools import combinations
from typing import Any, Optional
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

# =========================================================
# CONFIGURATION & CONSTANTS
# =========================================================

BASE_FOLDER = Path(__file__).resolve().parent.parent
# The app can point this elsewhere through the STRAT_OUTPUT_DIR environment variable.
OUTPUT_DIR = Path(os.environ.get("STRAT_OUTPUT_DIR") or (Path.home() / "Desktop" / "Cleaned Data"))

# --- Sale/return pair offsetting ---
PAIR_MAX_SPLIT_LINES = 4        # max lines on the split side (e.g. main + accessory + freebie + 1)
PAIR_MAX_DAYS = 31              # max days between rows of one pair; None = no limit
PAIR_SAME_EVENT_DAYS = 3        # rows this close in date count as one exchange/re-ring event and are paired first
PAIR_TOLERANCE_CENTS = 1        # allowed rounding difference (1 = 0.01) between the two sides
PAIR_POOL_LIMIT = 20            # per customer, only the N closest-dated rows are combined (speed guard)
PAIR_ITEM_COLUMNS = ("DESCRIPTION_1", "ITEM_CODE", "LONG_DESCRIPTION")  # item identity used to confirm same-basket returns/re-sales
PAIR_GROUP_POOL_LIMIT = 10      # max lines per side considered for multi-line (N-to-M) basket matches
IGNORED_CUSTOMER_NAMES = {      # shared/placeholder customers: never paired or rolled up (edit to match your data)
    "", "NAN", "NONE", "N/A", "NA", "UNKNOWN", "GUEST", "WALK-IN", "WALK IN", "WALKIN",
    "CASH", "CASH CUSTOMER", "POS CUSTOMER",
}
# Brands the interest step must leave alone (compared ignoring case and extra spaces). Same rule as the other cleaners.
IGNORED_INTEREST_BRANDS = {"UG INTEREST AMOUNT"}

REQUIRED_COLUMNS = [
    "STORE_NAME",
    "BRAND",
    "EXT_PRICE_W_TAX",
    "RECEIPT_NO",
    "CUSTOMER_NAME",
]

COLUMNS_TO_DROP = [
    "SERIAL_NO",
    "MOBILE_NUMBER",
    "DATABASE_NAME",
    "CARD_TYPE",
    "TYPE_OF_PAYMENT",
    "TERMS",
    "AUTHORIZATION_CODE",
    "USE_CASE",
    "UNIT_ORIG_PRICE_W_TAX",
    "UNIT_DISC_AMT_W_TAX",
    "UNIT_FINAL_PRICE_W_TAX",
]

STORE_TYPO_FIXES = {
    "ALTITUDE PIONER": "ALTITUDE PIONEER",
    "RAP FESTIVAL MALL": "RAPTOR FESTIVAL MALL",
    "RAP GATEWAY MALL": "RAPTOR GATEWAY",
    "RAP SM NORTH EDSA": "RAPTOR SM NORTH EDSA",
}

# Final store names (output naming convention).
STANDARD_STORE_NAMES = [
    "ALTITUDE ALABANG TOWN CENTER",
    "ALTITUDE CLARK",
    "ALTITUDE FESTIVAL MALL",
    "ALTITUDE GATEWAY MALL",
    "ALTITUDE GLORIETTA",
    "ALTITUDE GREENBELT 5",
    "ALTITUDE MEGAMALL",
    "ALTITUDE PARK TRIANGLE",
    "ALTITUDE PIONEER",
    "ALTITUDE RPM",
    "ALTITUDE SM NUVALI",
    "ALTITUDE TRINOMA",
    "ECOFLOW SM CITY CALAMBA",
    "ECOFLOW SM CITY CLARK",
    "ECOFLOW SM CITY FAIRVIEW",
    "ECOFLOW SM CITY TAYTAY",
    "ECOFLOW SM DASMA",
    "ECOFLOW SM GRAND CENTRAL",
    "ECOFLOW SM MALL OF ASIA",
    "ECOFLOW SM MARILAO",
    "ECOFLOW SM MEGAMALL",
    "ECOFLOW SM NORTH EDSA",
    "ECOFLOW SM CITY BAGUIO",
    "ECOFLOW SM NUVALI",
    "ECOFLOW SM PAMPANGA",
    "INSTA360 FESTIVAL MALL",
    "INSTA360 ROBINSON MANILA",
    "INSTA360 SM MALL OF ASIA",
    "INSTA360 SM MEGAMALL",
    "INSTA360 SM NORTH EDSA",
    "OURA GLORIETTA",
    "OURA SM AURA",
    "OURA SM MOA",
    "OURA SMNE",
    "OURA SM NUVALI",
    "RAPTOR SM DASMA",
    "RAPTOR FESTIVAL MALL",
    "RAPTOR GATEWAY",
    "RAPTOR GLORIETTA",
    "RAPTOR GRAND CENTRAL",
    "RAPTOR SM NORTH EDSA",
    "RAPTOR UPTOWN MALL",
    "RINGCONN SM CITY BAGUIO",
    "UG ALABANG",
    "UG BGC",
    "UG GREENHILLS",
    "UG MALL OF ASIA",
    "UG UPTOWN MALL",
    "UG VERTIS NORTH",
    "ZENITH EASTWOOD",
    "ZENITH GLORIETTA",
    "ZENITH PIONEER",
    "ZENITH SHANGRI-LA",
]

# Raw-file store names that differ from the standard name -> standard name.
# Matching ignores spaces/punctuation (see store_match_key), so "UP TOWN MALL" and "UPTOWN MALL" are the same.
STORE_NAME_OVERRIDES = {
    "OURA GLORIETTA 1": "OURA GLORIETTA",
    "OURA SM NORTH EDSA": "OURA SMNE",
    "RAPTOR GLORIETTA 2": "RAPTOR GLORIETTA",
    "RAPTOR UP TOWN MALL": "RAPTOR UPTOWN MALL",
    "UG MOA": "UG MALL OF ASIA",
    "UG VERTISNORTH": "UG VERTIS NORTH",
    "ZENITH GLORIETTA 4": "ZENITH GLORIETTA",
    "ZENITH SHANGRILA": "ZENITH SHANGRI-LA",
    "RAPTOR DASMA": "RAPTOR SM DASMA",
    "RINGCONN SM BAGUIO": "RINGCONN SM CITY BAGUIO",
    "ECOFLOW SM BAGUIO": "ECOFLOW SM CITY BAGUIO",
}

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
        "OURARW",
    ),
    "SALES DIVISION 2": (
        "INSTA360 ROBINSON MANILA",
        "RAPTOR UPTOWN MALL",
        "UG UPTOWN MALL",
        "UG BGC",
        "INSTA360 SM NORTH EDSA",
        "INSTA360 SM MEGAMALL",
        "UG GREENHILLS",
        "UG VERTIS NORTH",
        "INSTA360 FESTIVAL MALL",
        "INSTA360 SM MALL OF ASIA",
        "UG ALABANG",
        "UG MALL OF ASIA",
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
        "OURA SMNE",
        "RAPTOR SM NORTH EDSA",
    ),
}
SALES_DIVISION_BY_STORE = {store: division for division, stores in SALES_DIVISION_STORES.items() for store in stores}

DIRECT_STORES = ["ECOFLOW", "OURA", "RAPTOR","RAP", "INSTA360"]

EF_TAG_DEFAULT = "EF Others"
I360_TAG_DEFAULT = "I360 Others"
RAPTOR_TAG_DEFAULT = "RAPTOR OTHERS"
OURA_TAG_DEFAULT = "OURA OTHERS"
RINGCONN_TAG_DEFAULT = "RINGCONN OTHERS"

BRAND_RULES = {
    "ALTITUDE PIONEER": ["DJI", "INSTA360", "ECOFLOW", "RAPTOR", "YABER", "ENABOT"],
    "ZENITH": ["RINGCONN","OURA","BOOX","COROS","PLAUDAI","GARMIN","SHOKZ","LOOP","POLAR","RAYNEO","EARQUIS"],
    "ALTITUDE": ["ECOFLOW", "INSTA360", "DJI","RINGCONN", "OURA", "BOOX", "COROS","PLAUDAI", "RAPTOR","SHOKZ","YABER","FUJIFILM", "RAYNEO","ENABOT","POLAR","GARMIN","OCCULLI","EARQUIS","VULCROX","SONY"],
    "UG": ["ECOFLOW", "INSTA360", "DJI", "RINGCONN","ANKER","OURA","SHOKZ","YABER","GARMIN","PLAUDAI","RAYNEO","BOOX","COROS","POLAR","RAPTOR","OCCULLI","EARQUIS","SONY"],
}

# =========================================================
# HELPER FUNCTIONS: TEXT & HEADER PROCESSING
# =========================================================

ILLEGAL_XML_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
TEXT_ID_COLUMNS = ["STORE_CODE", "RECEIPT_NO", "DESCRIPTION_1"]


def clean_cell(value: Any) -> Any:
    """Strips control characters Excel cannot store (they make the workbook writer fail) and blank-pads; empty text -> None."""
    if isinstance(value, str):
        value = ILLEGAL_XML_CHARS.sub("", value).strip()
        return value if value != "" else None
    return value


def to_text_id(value: Any) -> Any:
    """IDs (receipt number, store code, item code) as text, so 1001.0 / 1001 never differ and leading zeros survive."""
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return None
    if isinstance(value, (bool, np.bool_)):
        return str(value)
    if isinstance(value, (int, np.integer)):
        return str(int(value))
    if isinstance(value, (float, np.floating)):
        return str(int(value)) if float(value).is_integer() else str(value)
    return str(value).strip()


def normalize_header(value) -> str:
    if pd.isna(value):
        return ""
    return str(value).strip().upper().replace("\n", " ")

def clean_text(series: pd.Series) -> pd.Series:
    return (
        series.fillna("")
        .astype(str)
        .str.strip()
        .str.upper()
        .str.replace(r"\s+", " ", regex=True)
    )

def contains_term(text: str, term: str) -> bool:
    pattern = rf"(?<![A-Z0-9]){re.escape(term)}(?![A-Z0-9])"
    return bool(re.search(pattern, text))

def fix_store_typos_vectorized(series: pd.Series) -> pd.Series:
    res = series.copy()
    for wrong, correct in STORE_TYPO_FIXES.items():
        mask = res.str.startswith(wrong)
        if mask.any():
            res.loc[mask] = res.loc[mask].str.replace(wrong, correct, regex=False)
    return res

def store_match_key(name: str) -> str:
    """Compact key for store matching: uppercase letters/digits only (ignores spaces, hyphens, etc.)."""
    return re.sub(r"[^A-Z0-9]", "", str(name).upper())

def _build_store_lookup() -> dict:
    lookup = {store_match_key(n): n for n in STANDARD_STORE_NAMES}
    for raw, std in STORE_NAME_OVERRIDES.items():
        lookup[store_match_key(raw)] = std
    for raw, std in STORE_TYPO_FIXES.items():          # existing typo masking stays in effect
        lookup[store_match_key(raw)] = std
    return lookup

STORE_LOOKUP = _build_store_lookup()

def standardize_store_names(series: pd.Series) -> pd.Series:
    """Masks raw store names into the standard store naming convention. Unknown stores are left unchanged."""
    fixed = fix_store_typos_vectorized(series)
    return fixed.map(lambda s: STORE_LOOKUP.get(store_match_key(s), s))

def read_data_file(file_path: Path, header=None, nrows=None) -> pd.DataFrame:
    if file_path.suffix.lower() in [".xls", ".xlsx", ".xlsm"]:
        return pd.read_excel(file_path, header=header, nrows=nrows)
    return pd.read_csv(file_path, header=header, nrows=nrows)

MONTH_ABBR = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
MONTH_FULL = ["JANUARY", "FEBRUARY", "MARCH", "APRIL", "MAY", "JUNE", "JULY", "AUGUST", "SEPTEMBER", "OCTOBER", "NOVEMBER", "DECEMBER"]
MONTH_LOOKUP = {m.upper(): i for i, m in enumerate(MONTH_ABBR, start=1)}

RE_DMY_TEXT = re.compile(r"^(\d{1,2})[-/. ]([A-Za-z]{3,9})[-/. ,]+(\d{2}|\d{4})$")
RE_ISO = re.compile(r"^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ].*)?$")
RE_SLASH = re.compile(r"^(\d{1,2})/(\d{1,2})/(\d{4}|\d{2})$")
RE_SERIAL_TEXT = re.compile(r"^\d{5}(?:\.\d+)?$")
RE_TIME_SUFFIX = re.compile(r"[T\s]+\d{1,2}:\d{2}.*$")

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

def to_date_only(value: Any) -> Optional[pd.Timestamp]:
    """Receipt date without time-of-day. Falls back to pandas for formats parse_date_value does not know."""
    ts = parse_date_value(value)
    if ts is None and value is not None and not (not isinstance(value, str) and pd.isna(value)) and str(value).strip():
        fallback = pd.to_datetime(RE_TIME_SUFFIX.sub("", str(value).strip()), errors="coerce", dayfirst=True)
        ts = fallback.normalize() if pd.notna(fallback) else None
    return ts

DATE_DISPLAY_FORMAT = "mm/dd/yyyy"   # how receipt dates are shown in Excel (MM/DD/YYYY)


def format_date_columns(ws) -> None:
    """Show RCPT_DATE as MM/DD/YYYY. Cells remain real Excel dates, so sorting, filters and pivots still work."""
    headers = [cell.value for cell in ws[1]]
    for col_idx, name in enumerate(headers, start=1):
        if name == "RCPT_DATE":
            for (cell,) in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx):
                cell.number_format = DATE_DISPLAY_FORMAT


def _add_table(ws, table_name: str, style: str) -> None:
    """Excel table over a freshly written sheet. A table needs at least one data row to open cleanly in Excel, so a sheet
    with only a header row (e.g. an audit log with nothing removed) is left as plain headers."""
    if ws.max_row < 2:
        return
    table = Table(displayName=table_name, ref=f"A1:{get_column_letter(ws.max_column)}{ws.max_row}")
    table.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=True)
    ws.add_table(table)


def dates_for_excel(frame: pd.DataFrame) -> pd.DataFrame:
    """Return a copy whose date columns hold calendar dates only (no time-of-day) for Excel output."""
    frame = frame.copy()
    for col in frame.columns:
        if col == "RCPT_DATE" or pd.api.types.is_datetime64_any_dtype(frame[col]):
            frame[col] = pd.to_datetime(frame[col], errors="coerce").dt.date
    return frame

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

def roll_up_accessories(df: pd.DataFrame, price_col="EXT_PRICE_W_TAX") -> pd.DataFrame:
    """Rolls up adapter, socket, or accessory values into the main high-value unit for the customer (vectorized).
    Shared/placeholder customers (IGNORED_CUSTOMER_NAMES) are never rolled up."""
    if "CUSTOMER_NAME" not in df.columns or "LONG_DESCRIPTION" not in df.columns:
        return df

    desc_clean = df["LONG_DESCRIPTION"].fillna("").astype(str).str.upper()
    is_accessory = desc_clean.str.contains("ADAPTER|ADAPTOR|ACCESSORY|CABLES|CABLE|POUCH|CHARGER|SOCKET", regex=True, na=False)
    if not is_accessory.any():
        return df

    accessories_df = df[is_accessory]
    main_df = df[~is_accessory].copy()
    use_brand = False   # this cleaner rolls into the highest-priced item of the customer, any brand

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
        if str(cust).strip().upper() in IGNORED_CUSTOMER_NAMES:   # "WALK-IN" is many different people, not one customer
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
# MONOBRAND TAGGING LOGIC
# =========================================================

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

def create_i360_tag(desc: str) -> str:
    if "BUNDLE" not in desc and "EDITION" not in desc and "GB" not in desc:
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
    if any(k in desc for k in ["RING 4", "RING4"]):
        return "OURA RING 4"
    elif any(k in desc for k in ["CHARGER", "SIZING KIT","PROTECTOR","CHARGING CABLE"]):      
        return OURA_TAG_DEFAULT
    elif any(k in desc for k in ["RING 5", "RING5"]):
        return "OURA RING 5"
    return OURA_TAG_DEFAULT

def create_ringconn_tag(desc: str) -> str:
    if any(k in desc for k in ["GEN 2 AIR", "GEN2AIR"]):
        return "RINGCONN GEN 2 AIR"
    elif any(k in desc for k in ["CHARGER", "SIZING KIT","PROTECTOR","CHARGING CABLE"]):
        return RINGCONN_TAG_DEFAULT
    elif any(k in desc for k in ["GEN 2", "GEN2"]):
        return "RINGCONN GEN 2"
    elif any(k in desc for k in ["GEN 3", "GEN3", "THE ONE"]):
        return "RINGCONN GEN 3"
    return RINGCONN_TAG_DEFAULT

def resolve_product_tag(brand: str, long_description: str) -> str:
    bnd = str(brand).strip().upper()
    desc = str(long_description).upper()
    if bnd == "RAPTOR":
        return create_raptor_tag(desc)
    elif bnd == "ECOFLOW":
        return create_ef_tag(desc)
    elif bnd == "INSTA360":
        return create_i360_tag(desc)
    elif bnd == "OURA":
        return create_oura_tag(desc)
    elif bnd == "RINGCONN":
        return create_ringconn_tag(desc)
    return ""

# =========================================================
# DATA CLEANING & OPTIMIZED FILTERING WITH AUDIT LOGGING
# =========================================================

def create_channel(store: str) -> str:
    if not store:
        return ""
    if store.startswith("ALTITUDE PIONEER"):
        return "ALTITUDE PIONEER"
    return store.split()[0]

def create_category(store: str, brand: str) -> str:
    if not store:
        return ""
    for name in DIRECT_STORES:
        if contains_term(store, name):
            return name
    for store_key, allowed_brands in BRAND_RULES.items():
        if contains_term(store, store_key):
            if not brand:
                return "OTHER BRANDS"
            for item in allowed_brands:
                if contains_term(brand, item):
                    return item
            return "OTHER BRANDS"
    return ""

def clean_special_brands(df: pd.DataFrame, audit_log: list) -> pd.DataFrame:
    """
    Brand masking (same rules in every cleaner):
      JINKO             -> the brand written at the start of LONG_DESCRIPTION, spelled as it is elsewhere in the file
                           (so "Raptor ..." becomes Raptor, not a second spelling "RAPTOR"); otherwise that first word upper-cased
      "*" + Akaso desc  -> Akaso
      anything PLAUD*   -> PlaudAi
      ZZ                -> the first word of LONG_DESCRIPTION, except Paper Bags (removed at the end by remove_zz_paper_bags)
    """
    if "BRAND" not in df.columns or "LONG_DESCRIPTION" not in df.columns:
        return df

    def brand_now() -> pd.Series:
        return df["BRAND"].fillna("").astype(str).str.strip()

    long_desc = df["LONG_DESCRIPTION"].fillna("").astype(str)

    # Cadence rule kept as it was: a JINKO line that mentions Raptor anywhere in its description is Raptor
    df.loc[brand_now().str.upper().eq("JINKO") & long_desc.str.contains("Raptor", case=False, na=False), "BRAND"] = "RAPTOR"

    brand = brand_now()
    mask_jinko = brand.str.upper().eq("JINKO")
    if mask_jinko.any():
        known: dict = {}
        for b in brand[~brand.str.upper().isin(["", "JINKO", "*", "ZZ"])].value_counts().index:   # most common spelling first
            known.setdefault(b.casefold(), b)
        first_word = long_desc[mask_jinko].str.split().str[0].fillna("")
        resolved = first_word.map(lambda w: known.get(w.casefold()))
        fallback = first_word.str.upper().where(first_word.ne(""), "JINKO")
        df.loc[mask_jinko, "BRAND"] = resolved.fillna(fallback)

    brand = brand_now()
    df.loc[brand.eq("*") & long_desc.str.contains("Akaso", case=False, na=False), "BRAND"] = "Akaso"

    brand = brand_now()
    df.loc[brand.str.upper().str.contains("PLAUD", na=False), "BRAND"] = "PlaudAi"

    brand = brand_now()
    mask_zz = brand.str.upper().eq("ZZ")
    if mask_zz.any():
        has_paper_bag = long_desc.str.contains("Paper Bag", case=False, na=False)

        # Paper Bag rows are kept here; remove_zz_paper_bags() removes them at the very end of the run
        mask_rename = mask_zz & ~has_paper_bag
        if mask_rename.any():
            df.loc[mask_rename, "BRAND"] = long_desc[mask_rename].map(lambda d: d.split()[0].capitalize() if d.split() else "ZZ")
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
# INTEREST AUDIT (read-only)
# Records what the interest step did so it can be checked in the "Removal Audit Log" sheet.
# The audit itself is read-only; match_interest_to_sales() decides which receipt each interest line joins.
# =========================================================

def _receipt_key(frame: pd.DataFrame) -> pd.Series:
    """One text key per receipt + customer (same grouping the interest step uses)."""
    return frame["RECEIPT_NO"].astype(str) + "||" + frame["CUSTOMER_NAME"].fillna("").astype(str)


def _sale_sums_by_receipt(frame: pd.DataFrame, price_col: str) -> pd.Series:
    """Total sale amount per receipt + customer. Called before and after the interest step."""
    amounts = pd.to_numeric(frame[price_col], errors="coerce").fillna(0)
    return amounts.groupby(_receipt_key(frame).to_numpy()).sum()


INTEREST_MATCH_LABELS = {
    1: "Receipt + Customer",
    2: "Store + Customer + Same Date",
    3: "Store + Customer, Nearest Date",
    4: "Customer Only, Nearest Date (Other Store)",
}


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




# =========================================================
# MAIN PROCESSING FUNCTION
# =========================================================

# =========================================================
# EXCLUDED STORES
# =========================================================

# Stores that must never appear in the cleaned output. Every row of these stores is removed automatically and
# listed in the "Removal Audit Log" sheet. Matching ignores case, punctuation and spaces, and also catches names
# that merely contain the text (e.g. "ALLOCATION WAREHOUSE - MAIN"). Add more names here to exclude more stores.
EXCLUDED_STORES = ("ALLOCATION WAREHOUSE",)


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


def process_cadence(input_file_path, progress=None):
    input_path = Path(input_file_path)
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found:\n{input_path}")

    audit_log = []
    say = progress or (lambda _msg: None)   # stage messages shown live in the app
    say("Finding header row…")

    preview = read_data_file(input_path, header=None, nrows=100)
    required = set(REQUIRED_COLUMNS)
    header_row = None

    for row_index, row in preview.iterrows():
        row_values = {normalize_header(value) for value in row.tolist()}
        if required.issubset(row_values):
            header_row = row_index
            break

    if header_row is None:
        raise ValueError(f"Could not find all required columns in the first 100 rows:\n{REQUIRED_COLUMNS}")

    say("Reading file…")
    df = read_data_file(input_path, header=header_row)
    df.columns = df.columns.astype(str).str.strip().str.upper().str.replace(r"\s+", " ", regex=True)
    df = df.loc[:, ~df.columns.str.contains('UNNAMED', case=False)]

    for col in df.columns:
        if not (pd.api.types.is_numeric_dtype(df[col]) or pd.api.types.is_datetime64_any_dtype(df[col])):
            df[col] = df[col].map(clean_cell)
    df = df.dropna(how="all").reset_index(drop=True)
    for col in TEXT_ID_COLUMNS:
        if col in df.columns:
            df[col] = df[col].map(to_text_id)

    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise KeyError(f"Missing required column(s): {missing}")
    rows_in = len(df)

    # Convert to numeric early
    df["EXT_PRICE_W_TAX"] = pd.to_numeric(
        df["EXT_PRICE_W_TAX"].astype(str).str.replace(",", "").str.strip(), 
        errors="coerce"
    ).fillna(0)
    
    if "SOLD_QTY" in df.columns:
        df["SOLD_QTY"] = pd.to_numeric(
            df["SOLD_QTY"].astype(str).str.replace(",", "").str.strip(), 
            errors="coerce"
        ).fillna(0)

    # Receipt dates: calendar date only (no time-of-day), so day-level grouping and pair matching are exact
    if "RCPT_DATE" in df.columns:
        df["RCPT_DATE"] = pd.to_datetime([parse_date_value(v) for v in df["RCPT_DATE"]], errors="coerce")

    say("Removing Allocation Warehouse store…")
    # Allocation Warehouse is not a real store: its rows are removed up front (and logged in the audit sheet)
    df = remove_excluded_stores(df, audit_log)

    say("Removing Store Credit lines…")
    df = remove_store_credits(df, audit_log)

    say("Standardizing customers and brands…")
    # Run preprocessing steps
    df = fuzzy_normalize_customers(df, "CUSTOMER_NAME")
    df = clean_special_brands(df, audit_log)

    say("Applying interest lines…")
    def _has_interest(column: str) -> pd.Series:
        if column not in df.columns:
            return pd.Series(False, index=df.index)
        return df[column].fillna("").astype(str).str.contains("INTEREST", case=False)

    # Rows of an ignored brand (e.g. "UG Interest Amount") are never treated as interest lines.
    ignored_brand = (
        (df["BRAND"] if "BRAND" in df.columns else pd.Series("", index=df.index))
        .fillna("").astype(str).str.replace(r"\s+", " ", regex=True).str.strip().str.upper()
        .isin(IGNORED_INTEREST_BRANDS)
    )
    interest_mask = (_has_interest("BRAND") | _has_interest("LONG_DESCRIPTION") | _has_interest("DESCRIPTION_1")) & ~ignored_brand

    if interest_mask.any():
        interest_df = df[interest_mask].copy()
        df = df[~interest_mask].copy()
        df["CUSTOMER_NAME"] = df["CUSTOMER_NAME"].fillna("")
        interest_df["CUSTOMER_NAME"] = interest_df["CUSTOMER_NAME"].fillna("")
        interest_matches = match_interest_to_sales(interest_df, df, "EXT_PRICE_W_TAX")
        interest_hit = interest_matches["TIER"].to_numpy() > 0
        interest_sales_before = _sale_sums_by_receipt(df, "EXT_PRICE_W_TAX")  # audit only
        interest_grouped = (
            interest_df.loc[interest_hit, "EXT_PRICE_W_TAX"]
            .groupby([interest_matches.loc[interest_hit, "TARGET_RECEIPT"].rename("RECEIPT_NO"),
                      interest_matches.loc[interest_hit, "TARGET_CUSTOMER"].rename("CUSTOMER_NAME")])
            .sum().reset_index(name="TOTAL_INTEREST")
        )
        if interest_grouped.empty:
            df["TOTAL_INTEREST"] = 0.0
        else:
            interest_grouped["RECEIPT_NO"] = interest_grouped["RECEIPT_NO"].astype(df["RECEIPT_NO"].dtype)
            df = df.merge(interest_grouped, on=["RECEIPT_NO", "CUSTOMER_NAME"], how="left")
            df["TOTAL_INTEREST"] = df["TOTAL_INTEREST"].fillna(0)
        receipt_totals = df.groupby(["RECEIPT_NO", "CUSTOMER_NAME"])["EXT_PRICE_W_TAX"].transform("sum")
        receipt_lines = df.groupby(["RECEIPT_NO", "CUSTOMER_NAME"])["EXT_PRICE_W_TAX"].transform("size")
        # Receipt nets to zero (e.g. sale + return): split evenly so the interest is not lost
        proportion = np.where(receipt_totals.eq(0), 1.0 / receipt_lines, df["EXT_PRICE_W_TAX"] / receipt_totals.replace(0, 1))
        # A line with no receipt number has no receipt group (receipt_totals is NaN): it gets no interest. Without this its
        # price became NaN and the sale silently disappeared from every total.
        proportion = np.nan_to_num(proportion, nan=0.0)
        df["EXT_PRICE_W_TAX"] += df["TOTAL_INTEREST"] * proportion
        df = df.drop(columns=["TOTAL_INTEREST"])
        audit_log.append(build_interest_audit(
            interest_df, interest_sales_before, _sale_sums_by_receipt(df, "EXT_PRICE_W_TAX"), "EXT_PRICE_W_TAX",
            applied_reason="Interest Line - Spread Across Receipt Sale Lines",
            unapplied_reason="Interest Line - NOT ADDED (no sale line found by receipt, store + customer, or customer; interest amount dropped)",
            matches=interest_matches,
        ))

    to_drop = [c for c in COLUMNS_TO_DROP if c in df.columns]
    df = df.drop(columns=to_drop)

    # Log and filter zero-price rows
    zero_price_mask = df["EXT_PRICE_W_TAX"] == 0
    if zero_price_mask.any():
        zero_df = df[zero_price_mask].copy()
        zero_df["REMOVAL_REASON"] = "Zero Sale Amount / Price"
        audit_log.append(zero_df)
        df = df[~zero_price_mask].copy().reset_index(drop=True)

    say("Matching sale/return pairs…")
    df = remove_customer_sale_return_pairs(df, audit_log, "EXT_PRICE_W_TAX")

    say("Removing orphaned returns…")
    df = remove_orphaned_returns(df, audit_log, "EXT_PRICE_W_TAX")

    # Accessories are rolled up AFTER pairing so split baskets stay matchable line by line,
    # and leftover (genuine) returns are not swallowed into a sale.
    say("Rolling up accessories…")
    rows_before_rollup = len(df)
    df = roll_up_accessories(df, "EXT_PRICE_W_TAX")
    accessory_rows_merged = rows_before_rollup - len(df)

    say("Removing ZZ Paper Bag lines…")
    df = remove_zz_paper_bags(df, audit_log)
    say("Assigning channel, brand and tags…")
    df["STORE_NAME"] = standardize_store_names(clean_text(df["STORE_NAME"]))
    standard_names = set(STANDARD_STORE_NAMES)
    unmapped_stores = sorted(s for s in df["STORE_NAME"].unique() if s and s not in standard_names)
    df["BRAND"] = clean_text(df["BRAND"])
    if "SALES_DIVISION" not in df.columns:
        df.insert(df.columns.get_loc("STORE_NAME") + 1, "SALES_DIVISION", None)
    df["SALES_DIVISION"] = df["STORE_NAME"].str.upper().map(SALES_DIVISION_BY_STORE)

    df["CHANNEL"] = df["STORE_NAME"].apply(create_channel)
    df["CATEGORY"] = [create_category(s, b) for s, b in zip(df["STORE_NAME"], df["BRAND"])]
    
    current_long_desc = clean_text(df["LONG_DESCRIPTION"]) if "LONG_DESCRIPTION" in df.columns else pd.Series("", index=df.index)
    df["PRODUCT_TAG"] = [
        resolve_product_tag(bnd, desc)
        for bnd, desc in zip(df["BRAND"], current_long_desc)
    ]
    
    tail = ["CATEGORY", "CHANNEL", "PRODUCT_TAG"]
    df = df[[c for c in df.columns if c not in tail] + tail]

    say("Writing Excel file…")
    audit_df = None
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    yesterday_date = (datetime.date.today() - datetime.timedelta(days=1)).strftime("%Y-%m-%d")
    range_label = date_range_label(df["RCPT_DATE"]) if "RCPT_DATE" in df.columns else None
    base_filename = f"cleaned_cadence_{range_label or yesterday_date}"
    output_file = OUTPUT_DIR / f"{base_filename}.xlsx"

    counter = 1
    while output_file.exists():
        output_file = OUTPUT_DIR / f"{base_filename} ({counter}).xlsx"
        counter += 1

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        dates_for_excel(df).to_excel(writer, sheet_name="Cleaned Cadence Data", index=False)
        if audit_log:
            audit_df = pd.concat(audit_log, ignore_index=True)
            front = ["REMOVAL_REASON"] + [c for c in ("PAIR_ID", "PAIR_DATE_SPAN_DAYS") if c in audit_df.columns]
            for c in ("PAIR_ID", "PAIR_DATE_SPAN_DAYS"):
                if c in audit_df.columns:
                    audit_df[c] = audit_df[c].astype("Int64")
            cols = front + [c for c in audit_df.columns if c not in front]
            audit_df = audit_df[cols]
            dates_for_excel(audit_df).to_excel(writer, sheet_name="Removal Audit Log", index=False)
        else:
            pd.DataFrame(columns=["REMOVAL_REASON", "NOTE"]).to_excel(writer, sheet_name="Removal Audit Log", index=False)

        # Format the sheets in place while the workbook is still open: no second load and no second save of the file.
        say("Formatting workbook…")
        ws_main = writer.sheets["Cleaned Cadence Data"]
        _add_table(ws_main, "CadenceCleanTable", "TableStyleMedium2")
        ws_audit = writer.sheets["Removal Audit Log"]
        _add_table(ws_audit, "RemovalAuditTable", "TableStyleMedium7")

        format_date_columns(ws_main)
        format_date_columns(ws_audit)
        say("Saving workbook…")
    stats = _build_run_stats(rows_in, len(df), audit_df, unmapped_stores, accessory_rows_merged)
    return len(df), str(output_file), stats