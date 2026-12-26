"""Schema validation, column profiling, missing-value and duplicate inspection."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, List, Optional, Sequence, Tuple

import pandas as pd

from config import INTERNAL_META_COLS
from sheetflow.ingestion import LoadedTable
from sheetflow.utils import (
    blank_mask_series,
    canonical_header,
    get_business_columns,
    parse_dates_safe,
    to_numeric_safe,
)


@dataclass
class ValidationResult:
    """Schema validation summary for one uploaded file/worksheet."""

    source_name: str
    sheet_name: Optional[str]
    status: str  # "Valid", "Warning", "Error"
    row_count: int
    col_count: int
    file_size_display: str = ""
    missing_columns: List[str] = field(default_factory=list)
    extra_columns: List[str] = field(default_factory=list)
    case_or_space_mismatches: List[str] = field(default_factory=list)
    notes: List[str] = field(default_factory=list)
    info_notes: List[str] = field(default_factory=list)

    @property
    def can_merge(self) -> bool:
        return self.status != "Error"

    @property
    def friendly_status(self) -> str:
        return {"Valid": "Ready", "Warning": "Needs Review", "Error": "Skipped"}.get(self.status, self.status)


@dataclass
class DuplicateAnalysis:
    """Separates true exact duplicates from legitimate multi-line Order IDs."""

    exact_duplicate_extra_count: int
    exact_duplicate_rows: pd.DataFrame
    repeated_order_id_count: int = 0
    repeated_order_id_groups: int = 0
    multi_line_order_rows: pd.DataFrame = field(default_factory=pd.DataFrame)


def validate_tables(
    tables: Sequence[LoadedTable],
    required_columns: Optional[Sequence[str]] = None,
    match_case_and_whitespace: bool = True,
) -> List[ValidationResult]:
    """Validate loaded tables against required columns or the first valid file's schema.

    Informational layout notes (e.g. detected row-6 header) do NOT trigger a Warning status.
    Pass required_columns=[] to allow heterogeneous schemas across files.
    """
    results: List[ValidationResult] = []

    if required_columns is None:
        first_valid = next((t for t in tables if t.is_valid and t.col_count > 0), None)
        ref_cols = get_business_columns(first_valid.df) if first_valid else []
    else:
        ref_cols = [c for c in required_columns if str(c).strip() and c not in INTERNAL_META_COLS]

    ref_canonical = {canonical_header(c): c for c in ref_cols}

    for table in tables:
        if not table.is_valid:
            results.append(
                ValidationResult(
                    source_name=table.source_name,
                    sheet_name=table.sheet_name,
                    status="Error",
                    row_count=0,
                    col_count=0,
                    file_size_display=table.display_size,
                    notes=[table.error or "Failed to load file."],
                )
            )
            continue

        actual_cols = get_business_columns(table.df)
        actual_set = set(actual_cols)
        ref_set = set(ref_cols)

        missing_exact = [c for c in ref_cols if c not in actual_set]
        extra_exact = [c for c in actual_cols if c not in ref_set] if ref_cols else []

        case_space_mismatches: List[str] = []
        truly_missing: List[str] = []
        truly_extra: List[str] = []

        actual_canonical = {canonical_header(c): c for c in actual_cols}
        for col in missing_exact:
            key = canonical_header(col)
            if key in actual_canonical:
                case_space_mismatches.append(f"'{actual_canonical[key]}' vs '{col}'")
                if match_case_and_whitespace:
                    truly_missing.append(col)
            else:
                truly_missing.append(col)

        for col in extra_exact:
            key = canonical_header(col)
            if key in ref_canonical and not match_case_and_whitespace:
                continue
            truly_extra.append(col)

        notes = list(table.warnings)
        info_notes = list(table.info_notes)
        real_warnings = list(table.warnings)
        status = "Valid"

        if truly_missing:
            status = "Error"
            if ref_cols and len(truly_missing) == len(ref_cols) and not case_space_mismatches:
                notes.append(
                    "Different column layout from the first file (0 matching columns). "
                    "Switch to 'Allow different columns (keep all files)' to include it."
                )
            else:
                notes.append(f"Missing required columns: {', '.join(truly_missing)}")
        elif case_space_mismatches or truly_extra or table.row_count == 0 or real_warnings:
            status = "Warning"

        if case_space_mismatches:
            notes.append("Header spacing/capitalization differences: " + "; ".join(case_space_mismatches))
        if truly_extra and not (ref_cols and len(truly_missing) == len(ref_cols)):
            notes.append(f"Extra columns: {', '.join(truly_extra)}")

        results.append(
            ValidationResult(
                source_name=table.source_name,
                sheet_name=table.sheet_name,
                status=status,
                row_count=table.row_count,
                col_count=len(actual_cols),
                file_size_display=table.display_size,
                missing_columns=truly_missing,
                extra_columns=truly_extra,
                case_or_space_mismatches=case_space_mismatches,
                notes=notes,
                info_notes=info_notes,
            )
        )

    return results


def inspect_missing_values(df: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Return (per_column_summary_df, rows_with_missing_df) without modifying df."""
    biz_cols = get_business_columns(df)
    if df.empty and not biz_cols:
        return pd.DataFrame(), pd.DataFrame()

    total_rows = len(df)
    summary_rows: List[dict[str, Any]] = []
    missing_masks = {}

    for col in biz_cols:
        series = df[col]
        is_missing = blank_mask_series(series)
        missing_masks[col] = is_missing
        missing_count = int(is_missing.sum())
        non_null_count = total_rows - missing_count
        missing_pct = (missing_count / total_rows * 100.0) if total_rows > 0 else 0.0

        samples = (
            series.loc[~is_missing]
            .drop_duplicates()
            .head(3)
            .map(lambda v: str(v)[:36])
            .tolist()
        )
        summary_rows.append(
            {
                "Column": col,
                "Data Type": str(series.dtype),
                "Non-Missing": non_null_count,
                "Missing Count": missing_count,
                "Missing %": round(missing_pct, 2),
                "Sample Values": ", ".join(samples) if samples else "—",
            }
        )

    summary_df = (
        pd.DataFrame(summary_rows)
        .sort_values(by=["Missing Count", "Column"], ascending=[False, True])
        .reset_index(drop=True)
    )

    if biz_cols:
        any_missing = pd.DataFrame(missing_masks).any(axis=1)
        rows_with_missing = df.loc[any_missing].copy()
    else:
        rows_with_missing = pd.DataFrame()
    return summary_df, rows_with_missing


def inspect_duplicates(
    df: pd.DataFrame,
    subset: Optional[Sequence[str]] = None,
    order_id_col: Optional[str] = None,
) -> DuplicateAnalysis:
    """Detect exact duplicates (ignoring internal source-file metadata) AND
    separately report legitimate multi-line orders sharing an Order ID.
    """
    biz_cols = get_business_columns(df)
    if df.empty or not biz_cols:
        return DuplicateAnalysis(0, pd.DataFrame())

    # Always exclude internal source metadata from duplicate comparisons.
    check_cols = [c for c in (subset or biz_cols) if c in biz_cols] or biz_cols
    all_dup_mask = df.duplicated(subset=check_cols, keep=False)
    extra_dup_mask = df.duplicated(subset=check_cols, keep="first")

    exact_dup_rows = df.loc[all_dup_mask].copy()
    exact_extra = int(extra_dup_mask.sum())

    repeated_order_rows = 0
    repeated_order_groups = 0
    multi_line_df = pd.DataFrame()

    if order_id_col and order_id_col in df.columns:
        non_blank_oid = ~blank_mask_series(df[order_id_col])
        oid_dup_mask = df[order_id_col].duplicated(keep=False) & non_blank_oid
        # Multi-line orders = repeated Order ID that are NOT exact full-row duplicates.
        multi_line_mask = oid_dup_mask & (~df.duplicated(subset=biz_cols, keep=False))
        multi_line_df = df.loc[multi_line_mask].copy()
        if not multi_line_df.empty:
            repeated_order_rows = int(len(multi_line_df))
            repeated_order_groups = int(multi_line_df[order_id_col].astype(str).nunique())

    return DuplicateAnalysis(
        exact_duplicate_extra_count=exact_extra,
        exact_duplicate_rows=exact_dup_rows,
        repeated_order_id_count=repeated_order_rows,
        repeated_order_id_groups=repeated_order_groups,
        multi_line_order_rows=multi_line_df,
    )


def build_column_profile(df: pd.DataFrame) -> pd.DataFrame:
    """Create a comprehensive per-column data profile for Data Preview."""
    biz_cols = get_business_columns(df)
    if not biz_cols:
        return pd.DataFrame()

    rows: List[dict[str, Any]] = []
    total = len(df)
    for col in biz_cols:
        s = df[col]
        is_miss = blank_mask_series(s)
        miss_count = int(is_miss.sum())
        miss_pct = round(miss_count / total * 100.0, 2) if total > 0 else 0.0
        unique_count = int(s.loc[~is_miss].astype(str).nunique())

        min_val = max_val = mean_val = "—"
        if pd.api.types.is_numeric_dtype(s):
            non_null = s.dropna()
            if not non_null.empty:
                min_val = f"{non_null.min():,.2f}"
                max_val = f"{non_null.max():,.2f}"
                mean_val = f"{non_null.mean():,.2f}"
        elif pd.api.types.is_datetime64_any_dtype(s):
            non_null = s.dropna()
            if not non_null.empty:
                min_val = non_null.min().strftime("%Y-%m-%d")
                max_val = non_null.max().strftime("%Y-%m-%d")

        rows.append(
            {
                "Column": col,
                "Type": str(s.dtype),
                "Non-Missing": total - miss_count,
                "Missing": miss_count,
                "Missing %": miss_pct,
                "Unique Values": unique_count,
                "Min": min_val,
                "Max": max_val,
                "Mean": mean_val,
            }
        )
    return pd.DataFrame(rows)


def identify_invalid_values(
    df: pd.DataFrame,
    date_columns: Sequence[str] = (),
    numeric_columns: Sequence[str] = (),
) -> pd.DataFrame:
    """Read-only scan for invalid dates, non-numeric financial strings, and negative/refund values."""
    issues: List[dict[str, Any]] = []

    for col in date_columns:
        if col not in df.columns:
            continue
        raw = df[col]
        non_blank = ~blank_mask_series(raw)
        parsed = parse_dates_safe(raw)
        invalid_mask = non_blank & parsed.isna()
        count = int(invalid_mask.sum())
        if count > 0:
            examples = raw.loc[invalid_mask].astype(str).drop_duplicates().head(3).tolist()
            issues.append(
                {
                    "Column": col,
                    "Issue Type": "Invalid Date",
                    "Severity": "Review",
                    "Affected Rows": count,
                    "Examples": ", ".join(examples),
                    "Suggested Action": "Fix date format in source or convert column carefully.",
                }
            )

    for col in numeric_columns:
        if col not in df.columns:
            continue
        raw = df[col]
        non_blank = ~blank_mask_series(raw)
        parsed = to_numeric_safe(raw)
        invalid_mask = non_blank & parsed.isna()
        bad_count = int(invalid_mask.sum())
        if bad_count > 0:
            examples = raw.loc[invalid_mask].astype(str).drop_duplicates().head(3).tolist()
            issues.append(
                {
                    "Column": col,
                    "Issue Type": "Non-Numeric Value",
                    "Severity": "Review",
                    "Affected Rows": bad_count,
                    "Examples": ", ".join(examples),
                    "Suggested Action": "Standardize numeric format or inspect text entries.",
                }
            )

        neg_mask = parsed.notna() & (parsed < 0)
        neg_count = int(neg_mask.sum())
        if neg_count > 0:
            examples = parsed.loc[neg_mask].head(3).map(lambda v: f"{v:,.2f}").tolist()
            issues.append(
                {
                    "Column": col,
                    "Issue Type": "Negative Value / Refund",
                    "Severity": "Info",
                    "Affected Rows": neg_count,
                    "Examples": ", ".join(examples),
                    "Suggested Action": "Confirm whether these are legitimate refunds or returns before changing.",
                }
            )

    return pd.DataFrame(issues)


def detect_category_variants(
    df: pd.DataFrame,
    columns: Sequence[str],
) -> pd.DataFrame:
    """Read-only detector for likely capitalization or whitespace variants in text columns.

    Never modifies df. Example: 'Mumbai Central' vs '  mumbai central '.
    """
    rows: List[dict[str, Any]] = []
    for col in columns:
        if col not in df.columns or col in INTERNAL_META_COLS:
            continue
        series = df[col]
        if not (pd.api.types.is_object_dtype(series) or pd.api.types.is_string_dtype(series)):
            continue
        non_blank = series.loc[~blank_mask_series(series)].astype(str)
        if non_blank.empty:
            continue

        grouped: dict[str, set[str]] = {}
        counts: dict[str, int] = {}
        for val in non_blank:
            key = " ".join(val.strip().lower().split())
            if not key:
                continue
            grouped.setdefault(key, set()).add(val)
            counts[key] = counts.get(key, 0) + 1

        for key, variants in grouped.items():
            if len(variants) > 1:
                sorted_vars = sorted(variants, key=lambda v: (v != v.strip(), v))
                rows.append(
                    {
                        "Column": col,
                        "Normalized Value": key,
                        "Variants Found": " | ".join(repr(v) for v in sorted_vars),
                        "Variant Count": len(variants),
                        "Affected Rows": counts[key],
                    }
                )
    return pd.DataFrame(rows)
