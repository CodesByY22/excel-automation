"""Central configuration for SheetFlow.

Modify product branding, color palette, supported currencies, and resource
limits here without editing application logic or UI templates.
"""

from __future__ import annotations

from dataclasses import dataclass
import os
from typing import Dict


# --- Product Identity ---
APP_NAME = "SheetFlow"
APP_TAGLINE = "From scattered spreadsheets to actionable insights."
APP_VERSION = "1.0.0"
APP_HERO_HEADLINE = "Turn hours of spreadsheet work into minutes."
APP_HERO_DESCRIPTION = (
    "Combine spreadsheets, clean inconsistent data, discover useful insights "
    "and generate professional reports from one workspace."
)
DEFAULT_WORKSPACE_NAME = "Untitled Workspace"

# --- Optional Custom Automation Contact Action ---
# Set via environment variable SHEETFLOW_CONTACT_URL (e.g., https://... or mailto:...)
# or update directly here before deploying for clients. Leave empty to avoid hardcoded links.
CONTACT_LABEL = os.getenv("SHEETFLOW_CONTACT_LABEL", "Request Custom Automation").strip() or "Request Custom Automation"
CONTACT_URL = os.getenv("SHEETFLOW_CONTACT_URL", "").strip()

# --- Resource & Safety Limits ---
MAX_FILE_SIZE_MB = 25
MAX_TOTAL_UPLOAD_MB = 100
MAX_FILES_PER_WORKSPACE = 20
MAX_SHEETS_SCANNED_PER_FILE = 25
MAX_PREVIEW_ROWS_HARD_LIMIT = 1000
DEFAULT_PREVIEW_PAGE_SIZE = 50
DEFAULT_LOW_STOCK_THRESHOLD = 15

SUPPORTED_EXTENSIONS = (".xlsx", ".xlsm", ".csv")
CSV_ENCODINGS = ("utf-8-sig", "utf-8", "cp1252", "latin-1")
CSV_DELIMITERS = (",", ";", "\t", "|")

# Internal metadata columns used to trace every row back to its origin.
META_SOURCE_FILE = "_sf_source_file"
META_SOURCE_SHEET = "_sf_source_sheet"
META_ROW_UID = "_sf_row_uid"
INTERNAL_META_COLS = (META_SOURCE_FILE, META_SOURCE_SHEET, META_ROW_UID)


@dataclass(frozen=True)
class CurrencyConfig:
    code: str
    symbol: str
    label: str
    excel_format: str
    indian_grouping: bool = False


CURRENCIES: Dict[str, CurrencyConfig] = {
    "INR": CurrencyConfig(
        code="INR",
        symbol="₹",
        label="INR (₹) — Indian Rupee",
        excel_format="[$₹-4009]#,##0.00",
        indian_grouping=True,
    ),
    "USD": CurrencyConfig(
        code="USD",
        symbol="$",
        label="USD ($) — US Dollar",
        excel_format="$#,##0.00",
    ),
    "EUR": CurrencyConfig(
        code="EUR",
        symbol="€",
        label="EUR (€) — Euro",
        excel_format="€#,##0.00",
    ),
    "GBP": CurrencyConfig(
        code="GBP",
        symbol="£",
        label="GBP (£) — British Pound",
        excel_format="£#,##0.00",
    ),
}
DEFAULT_CURRENCY_CODE = "INR"


# --- Design System Color Tokens ---
PALETTE = {
    "navy": "#0F172A",          # Primary text / dark headers
    "slate": "#334155",         # Secondary headings
    "muted": "#64748B",         # Captions / labels
    "border": "#E2E8F0",        # Subtle structural borders
    "bg_page": "#FFFFFF",       # Main canvas
    "bg_subtle": "#F8FAFC",     # Sidebar / table stripe / quiet card
    "bg_muted": "#F1F5F9",      # Pill / neutral badge
    "accent": "#059669",        # Emerald primary action
    "accent_dark": "#047857",   # Hover / strong emerald
    "accent_soft": "#ECFDF5",   # Soft emerald tint
    "blue": "#1D4ED8",          # Secondary analytical accent
    "blue_soft": "#EFF6FF",
    "amber": "#B45309",         # Warning text
    "amber_soft": "#FFFBEB",
    "red": "#B91C1C",           # Error text
    "red_soft": "#FEF2F2",
}

# OpenPyXL hex palette (without '#')
EXCEL_COLORS = {
    "primary": "0F172A",
    "accent": "059669",
    "accent_dark": "047857",
    "blue": "1E40AF",
    "slate": "475569",
    "border": "CBD5E1",
    "bg_subtle": "F8FAFC",
    "bg_muted": "F1F5F9",
    "white": "FFFFFF",
    "ok_bg": "DCFCE7",
    "ok_text": "166534",
    "warn_bg": "FEF3C7",
    "warn_text": "92400E",
    "err_bg": "FEE2E2",
    "err_text": "991B1B",
    "info_bg": "DBEAFE",
    "info_text": "1E40AF",
}

NAV_ITEMS = [
    "Overview",
    "New Workspace",
    "Data Preview",
    "Data Cleaning",
    "Analytics",
    "Export Report",
    "Help & Documentation",
]

WORKFLOW_STEPS = [
    "Upload",
    "Validate",
    "Clean",
    "Analyze",
    "Export",
]
