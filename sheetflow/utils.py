"""Shared security, formatting, hashing, and safe-parsing utilities.

Never logs spreadsheet cell contents or confidential user data.
"""

from __future__ import annotations

import hashlib
import logging
import re
from typing import Any

import pandas as pd

from config import CURRENCIES, CurrencyConfig, DEFAULT_CURRENCY_CODE, INTERNAL_META_COLS


logger = logging.getLogger("sheetflow")
if not logger.handlers:
    handler = logging.StreamHandler()
    handler.setFormatter(logging.Formatter("%(asctime)s | %(levelname)s | %(name)s | %(message)s"))
    logger.addHandler(handler)
    logger.setLevel(logging.INFO)


FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")
INVALID_EXCEL_SHEET_CHARS = re.compile(r"[\[\]:*?/\\]")
INVALID_FILENAME_CHARS = re.compile(r'[^A-Za-z0-9._-]+')


def sha256_bytes(data: bytes) -> str:
    """Compute SHA-256 hex digest for deduplicating uploaded files."""
    return hashlib.sha256(data).hexdigest()


def format_file_size(num_bytes: int) -> str:
    """Human-readable file size."""
    if num_bytes < 1024:
        return f"{num_bytes} B"
    if num_bytes < 1024 * 1024:
        return f"{num_bytes / 1024:.1f} KB"
    return f"{num_bytes / (1024 * 1024):.2f} MB"


def canonical_header(name: str) -> str:
    """Normalize a column header for comparison (whitespace, case, underscores, punctuation)."""
    text = str(name).replace("\n", " ").replace("\r", " ")
    text = text.replace("_", " ").replace("-", " ")
    text = re.sub(r"[^a-zA-Z0-9\s%]", " ", text)
    return " ".join(text.strip().lower().split())


def get_business_columns(df: pd.DataFrame) -> list[str]:
    """Return all DataFrame columns excluding internal SheetFlow metadata columns."""
    meta = set(INTERNAL_META_COLS)
    return [c for c in df.columns if c not in meta]


def strip_internal_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Return a copy of df without internal metadata columns."""
    cols = get_business_columns(df)
    return df[cols].copy()


def is_blank_value(value: Any) -> bool:
    """Return True for None, NaN/NaT, empty string, or whitespace-only string."""
    if value is None:
        return True
    if isinstance(value, str):
        return value.strip() == ""
    try:
        res = pd.isna(value)
        return bool(res) if not hasattr(res, "__len__") else False
    except (TypeError, ValueError):
        return False


def blank_mask_series(series: pd.Series) -> pd.Series:
    """Vectorized-friendly boolean mask identifying NaN/None/empty/whitespace values."""
    if pd.api.types.is_object_dtype(series) or pd.api.types.is_string_dtype(series):
        return series.isna() | series.map(lambda v: isinstance(v, str) and v.strip() == "")
    return series.isna()


def to_numeric_safe(series: pd.Series) -> pd.Series:
    """Parse numeric or currency-formatted strings without mutating the source column."""
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce")
    cleaned = (
        series.astype(str)
        .str.strip()
        .str.replace(r"[,$€£₹\s]", "", regex=True)
        .str.replace(r"^\((.+)\)$", r"-\1", regex=True)  # Accounting negative (123.45) -> -123.45
        .replace({"": None, "nan": None, "None": None, "NaN": None, "<NA>": None, "N/A": None, "-": None})
    )
    return pd.to_numeric(cleaned, errors="coerce")


def parse_dates_safe(series: pd.Series) -> pd.Series:
    """Parse mixed date formats safely without modifying the source column.

    Handles ISO YYYY-MM-DD unambiguously and treats DD-MM-YYYY / DD/MM/YYYY
    as day-first (matching Indian and international business spreadsheets).
    """
    if pd.api.types.is_datetime64_any_dtype(series):
        return series

    def _parse_one(val: Any) -> pd.Timestamp:
        if is_blank_value(val):
            return pd.NaT
        if isinstance(val, pd.Timestamp):
            return val
        if hasattr(val, "year") and hasattr(val, "month") and hasattr(val, "day"):
            return pd.Timestamp(val)
        text = str(val).strip()
        # ISO year-first format: YYYY-MM-DD or YYYY/MM/DD
        if re.match(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}", text):
            return pd.to_datetime(text, errors="coerce", dayfirst=False)
        # Day-first business formats: DD-MM-YYYY or DD/MM/YYYY
        if re.match(r"^\d{1,2}[-/]\d{1,2}[-/]\d{4}", text):
            return pd.to_datetime(text, errors="coerce", dayfirst=True)
        return pd.to_datetime(text, errors="coerce")

    return pd.to_datetime(series.map(_parse_one), errors="coerce")


def sanitize_formula_text(value: Any) -> Any:
    """Protect untrusted text from spreadsheet formula injection on Excel/CSV export.

    Preserves legitimate Python/NumPy numeric values and dates untouched.
    """
    if isinstance(value, str) and value and value[0] in FORMULA_PREFIXES:
        # Allow pure negative/positive numeric strings only if they cannot execute formulas;
        # Wait: even "-10+cmd" is risky, so strictly prefix non-plain-number strings.
        if value[0] == "-" and re.fullmatch(r"-\d+(\.\d+)?", value.strip()):
            return value
        return "'" + value
    return value


def sanitize_dataframe_for_csv(df: pd.DataFrame) -> pd.DataFrame:
    """Return a copy of df with formula-injection neutralization on text columns."""
    safe = df.copy()
    for col in safe.columns:
        if pd.api.types.is_object_dtype(safe[col]) or pd.api.types.is_string_dtype(safe[col]):
            safe[col] = safe[col].map(sanitize_formula_text)
    return safe


def safe_sheet_name(name: str, fallback: str = "Sheet") -> str:
    """Clean and truncate worksheet name to Excel's 31-character limit."""
    cleaned = INVALID_EXCEL_SHEET_CHARS.sub(" ", str(name)).strip()
    cleaned = " ".join(cleaned.split())
    if not cleaned:
        cleaned = fallback
    return cleaned[:31]


def safe_filename(stem: str, extension: str) -> str:
    """Produce a safe descriptive filename without illegal path characters."""
    cleaned = INVALID_FILENAME_CHARS.sub("_", str(stem).strip()).strip("_.")
    if not cleaned:
        cleaned = "sheetflow_report"
    ext = extension if extension.startswith(".") else f".{extension}"
    return f"{cleaned}{ext}"


def get_currency(code: str | None) -> CurrencyConfig:
    """Lookup CurrencyConfig by code with fallback to DEFAULT_CURRENCY_CODE."""
    if code and code in CURRENCIES:
        return CURRENCIES[code]
    return CURRENCIES[DEFAULT_CURRENCY_CODE]


def format_indian_number(value: float, decimals: int = 2) -> str:
    """Format a number using Indian digit grouping (e.g., 12,34,567.89)."""
    sign = "-" if value < 0 else ""
    abs_val = abs(value)
    formatted = f"{abs_val:.{decimals}f}"
    if "." in formatted:
        int_part, dec_part = formatted.split(".")
        dec_suffix = f".{dec_part}"
    else:
        int_part = formatted
        dec_suffix = ""

    if len(int_part) <= 3:
        return f"{sign}{int_part}{dec_suffix}"
    last_three = int_part[-3:]
    rest = int_part[:-3]
    groups = []
    while len(rest) > 2:
        groups.append(rest[-2:])
        rest = rest[:-2]
    if rest:
        groups.append(rest)
    groups.reverse()
    return f"{sign}{','.join(groups)},{last_three}{dec_suffix}"


def format_currency(value: float | int | None, currency_code: str = DEFAULT_CURRENCY_CODE, decimals: int = 2) -> str:
    """Format a monetary amount with the configured currency symbol and grouping."""
    if value is None:
        return "Unavailable"
    try:
        num = float(value)
        if pd.isna(num):
            return "Unavailable"
    except (TypeError, ValueError):
        return "Unavailable"
    cfg = get_currency(currency_code)
    sign = "-" if num < 0 else ""
    abs_num = abs(num)
    if cfg.indian_grouping:
        body = format_indian_number(abs_num, decimals=decimals)
    else:
        body = f"{abs_num:,.{decimals}f}"
    return f"{sign}{cfg.symbol}{body}"


def format_percent(value: float | int | None, decimals: int = 1) -> str:
    """Format percentage safely."""
    if value is None:
        return "Unavailable"
    try:
        num = float(value)
        if pd.isna(num):
            return "Unavailable"
    except (TypeError, ValueError):
        return "Unavailable"
    return f"{num:.{decimals}f}%"


def prepare_df_for_display(df: pd.DataFrame) -> pd.DataFrame:
    """Ensure mixed-type columns serialize reliably for Streamlit/PyArrow display."""
    display = df.copy()
    for col in display.columns:
        if pd.api.types.is_object_dtype(display[col]):
            display[col] = display[col].map(lambda v: "" if is_blank_value(v) else str(v))
    return display
