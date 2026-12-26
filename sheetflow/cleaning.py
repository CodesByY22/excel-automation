"""Non-destructive, auditable data cleaning engine for SheetFlow.

Every operation returns a new DataFrame and a CleaningStep record without
ever mutating the original imported dataset. Users can preview affected row
counts before applying, undo the last step, or reset to original.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from typing import Any, List, Optional, Sequence, Tuple

import pandas as pd

from config import INTERNAL_META_COLS
from sheetflow.utils import (
    blank_mask_series,
    get_business_columns,
    parse_dates_safe,
    to_numeric_safe,
)


@dataclass
class CleaningStep:
    """Single logged transformation for audit trail & Excel Cleaning History sheet."""

    step_number: int
    operation: str
    description: str
    affected_rows: int
    before_rows: int
    after_rows: int
    before_cols: int
    after_cols: int
    timestamp: str = field(default_factory=lambda: datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    is_destructive: bool = False
    params: dict[str, Any] = field(default_factory=dict)


@dataclass
class CleaningPreview:
    """Impact preview computed before applying any cleaning operation."""

    operation: str
    description: str
    affected_count: int
    is_destructive: bool
    sample_df: pd.DataFrame = field(default_factory=pd.DataFrame)
    warning: str = ""


def _biz_col_count(df: pd.DataFrame) -> int:
    return len(get_business_columns(df))


def _record_step(
    before_df: pd.DataFrame,
    after_df: pd.DataFrame,
    step_number: int,
    operation: str,
    description: str,
    affected_rows: int,
    is_destructive: bool = False,
    params: Optional[dict[str, Any]] = None,
) -> CleaningStep:
    return CleaningStep(
        step_number=step_number,
        operation=operation,
        description=description,
        affected_rows=affected_rows,
        before_rows=len(before_df),
        after_rows=len(after_df),
        before_cols=_biz_col_count(before_df),
        after_cols=_biz_col_count(after_df),
        is_destructive=is_destructive,
        params=params or {},
    )


def remove_duplicates_step(
    df: pd.DataFrame,
    subset: Optional[Sequence[str]] = None,
    keep: str = "first",
    step_number: int = 1,
    dry_run: bool = False,
) -> Tuple[pd.DataFrame, pd.DataFrame, CleaningStep]:
    """Remove exact or key-column duplicates, ignoring internal source-file metadata."""
    biz_cols = get_business_columns(df)
    target_cols = [c for c in (subset or biz_cols) if c in biz_cols] or biz_cols
    keep_mode = keep if keep in ("first", "last") else "first"

    dup_mask = df.duplicated(subset=target_cols, keep=keep_mode)
    removed = df.loc[dup_mask].copy()
    scope_label = "all business columns (excluding source metadata)" if not subset else ", ".join(target_cols)
    desc = f"Removed {len(removed):,} duplicate row(s) matching [{scope_label}] (kept '{keep_mode}')."

    if dry_run:
        step = _record_step(df, df.loc[~dup_mask], step_number, "Remove Duplicates", desc, len(removed), True)
        return df, removed, step

    cleaned = df.loc[~dup_mask].reset_index(drop=True)
    step = _record_step(
        df,
        cleaned,
        step_number,
        "Remove Duplicates",
        desc,
        len(removed),
        is_destructive=True,
        params={"subset": list(target_cols), "keep": keep_mode},
    )
    return cleaned, removed, step


def handle_missing_values_step(
    df: pd.DataFrame,
    strategy: str,
    columns: Optional[Sequence[str]] = None,
    fill_value: Any = None,
    step_number: int = 1,
    dry_run: bool = False,
) -> Tuple[pd.DataFrame, CleaningStep]:
    """Apply an explicit missing-value strategy.

    Strategies: 'drop_rows', 'fill_text', 'fill_custom_numeric', 'fill_median', 'fill_mean', 'fill_zero'.
    """
    biz_cols = get_business_columns(df)
    target_cols = [c for c in (columns or biz_cols) if c in biz_cols] or biz_cols
    cleaned = df.copy()
    affected = 0
    is_destructive = False

    if strategy == "drop_rows":
        is_destructive = True
        mask = pd.DataFrame({c: blank_mask_series(cleaned[c]) for c in target_cols}).any(axis=1)
        affected = int(mask.sum())
        desc = f"Dropped {affected:,} row(s) with missing values in [{', '.join(target_cols)}]."
        if not dry_run:
            cleaned = cleaned.loc[~mask].reset_index(drop=True)
        return (df if dry_run else cleaned), _record_step(
            df, df.loc[~mask] if dry_run else cleaned, step_number, "Drop Missing Rows", desc, affected, True
        )

    if strategy == "fill_text":
        val = str(fill_value if fill_value is not None else "Not Provided")
        for col in target_cols:
            if pd.api.types.is_object_dtype(cleaned[col]) or pd.api.types.is_string_dtype(cleaned[col]):
                miss = blank_mask_series(cleaned[col])
                cnt = int(miss.sum())
                if cnt:
                    affected += cnt
                    if not dry_run:
                        cleaned.loc[miss, col] = val
        desc = f"Filled {affected:,} blank text cell(s) in [{', '.join(target_cols)}] with '{val}'."
    elif strategy in ("fill_zero", "fill_custom_numeric", "fill_median", "fill_mean"):
        for col in target_cols:
            if not pd.api.types.is_numeric_dtype(cleaned[col]):
                continue
            miss = cleaned[col].isna()
            cnt = int(miss.sum())
            if not cnt:
                continue
            if strategy == "fill_zero":
                rep = 0
            elif strategy == "fill_custom_numeric":
                rep = float(fill_value if fill_value not in (None, "") else 0)
            elif strategy == "fill_median":
                rep = float(cleaned[col].median()) if cleaned[col].notna().any() else 0.0
            else:
                rep = round(float(cleaned[col].mean()), 2) if cleaned[col].notna().any() else 0.0
            affected += cnt
            if not dry_run:
                cleaned.loc[miss, col] = rep
        label_map = {
            "fill_zero": "0 (explicitly approved)",
            "fill_custom_numeric": str(fill_value),
            "fill_median": "column median",
            "fill_mean": "column mean",
        }
        desc = f"Filled {affected:,} missing numeric cell(s) with {label_map[strategy]}."
    else:
        desc = "No missing-value change applied."

    return (df if dry_run else cleaned), _record_step(
        df, cleaned, step_number, "Fill Missing Values", desc, affected, is_destructive
    )


def trim_whitespace_step(
    df: pd.DataFrame,
    columns: Optional[Sequence[str]] = None,
    collapse_spaces: bool = True,
    step_number: int = 1,
    dry_run: bool = False,
) -> Tuple[pd.DataFrame, CleaningStep]:
    """Strip leading/trailing spaces (and optionally collapse double internal spaces)."""
    biz_cols = get_business_columns(df)
    target_cols = [c for c in (columns or biz_cols) if c in biz_cols] or biz_cols
    cleaned = df.copy()
    affected = 0

    for col in target_cols:
        if pd.api.types.is_object_dtype(cleaned[col]) or pd.api.types.is_string_dtype(cleaned[col]):
            orig = cleaned[col]

            def _clean(val: Any) -> Any:
                if not isinstance(val, str):
                    return val
                out = val.strip()
                if collapse_spaces:
                    out = " ".join(out.split())
                return out

            updated = orig.map(_clean)
            changed = (orig != updated) & orig.notna() & updated.notna()
            affected += int(changed.sum())
            if not dry_run:
                cleaned[col] = updated

    desc = f"Trimmed whitespace in {affected:,} cell(s) across [{', '.join(target_cols)}]."
    return (df if dry_run else cleaned), _record_step(df, cleaned, step_number, "Trim Whitespace", desc, affected)


def normalize_case_step(
    df: pd.DataFrame,
    columns: Sequence[str],
    mode: str = "title",  # "title", "upper", "lower"
    step_number: int = 1,
    dry_run: bool = False,
) -> Tuple[pd.DataFrame, CleaningStep]:
    """Normalize text capitalization on selected columns."""
    cleaned = df.copy()
    affected = 0
    fn_map = {
        "title": lambda s: s.title(),
        "upper": lambda s: s.upper(),
        "lower": lambda s: s.lower(),
    }
    fn = fn_map.get(mode, lambda s: s.title())

    for col in columns:
        if col not in cleaned.columns or col in INTERNAL_META_COLS:
            continue
        if pd.api.types.is_object_dtype(cleaned[col]) or pd.api.types.is_string_dtype(cleaned[col]):
            orig = cleaned[col]
            updated = orig.map(lambda v: fn(v) if isinstance(v, str) else v)
            changed = (orig != updated) & orig.notna() & updated.notna()
            affected += int(changed.sum())
            if not dry_run:
                cleaned[col] = updated

    desc = f"Applied {mode} case to {affected:,} cell(s) in [{', '.join(columns)}]."
    return (df if dry_run else cleaned), _record_step(df, cleaned, step_number, "Normalize Case", desc, affected)


def rename_column_step(
    df: pd.DataFrame,
    old_name: str,
    new_name: str,
    step_number: int = 1,
) -> Tuple[pd.DataFrame, CleaningStep]:
    """Rename a single column safely (rejects collisions and empty names)."""
    new_clean = str(new_name).strip()
    if not new_clean:
        raise ValueError("New column name cannot be empty.")
    if old_name not in df.columns:
        raise ValueError(f"Column '{old_name}' does not exist.")
    if new_clean in df.columns and new_clean != old_name:
        raise ValueError(f"A column named '{new_clean}' already exists.")

    cleaned = df.rename(columns={old_name: new_clean}).copy()
    desc = f"Renamed column '{old_name}' to '{new_clean}'."
    return cleaned, _record_step(df, cleaned, step_number, "Rename Column", desc, len(cleaned))


def remove_columns_step(
    df: pd.DataFrame,
    columns: Sequence[str],
    step_number: int = 1,
) -> Tuple[pd.DataFrame, CleaningStep]:
    """Remove selected business columns (never drops internal source metadata)."""
    to_drop = [c for c in columns if c in df.columns and c not in INTERNAL_META_COLS]
    if not to_drop:
        raise ValueError("No valid columns selected to remove.")
    cleaned = df.drop(columns=to_drop).copy()
    desc = f"Removed column(s): {', '.join(to_drop)}."
    return cleaned, _record_step(
        df, cleaned, step_number, "Remove Columns", desc, len(to_drop), is_destructive=True
    )


def convert_column_type_step(
    df: pd.DataFrame,
    column: str,
    target_type: str,  # "text", "numeric", "integer", "date"
    date_format: str = "%Y-%m-%d",
    step_number: int = 1,
) -> Tuple[pd.DataFrame, CleaningStep]:
    """Convert a column to text, numeric, integer, or standardized date format."""
    if column not in df.columns:
        raise ValueError(f"Column '{column}' not found.")
    cleaned = df.copy()
    before_non_null = int((~blank_mask_series(cleaned[column])).sum())

    if target_type == "text":
        cleaned[column] = cleaned[column].map(lambda v: None if pd.isna(v) else str(v))
        desc = f"Converted '{column}' to text."
        affected = before_non_null
    elif target_type == "numeric":
        parsed = to_numeric_safe(cleaned[column])
        affected = int(parsed.notna().sum())
        coerced = max(0, before_non_null - affected)
        cleaned[column] = parsed
        desc = f"Standardized '{column}' as numeric ({affected:,} valid value(s)" + (
            f", {coerced:,} could not parse → blank)." if coerced else ")."
        )
    elif target_type == "integer":
        parsed = to_numeric_safe(cleaned[column]).round(0).astype("Int64")
        affected = int(parsed.notna().sum())
        cleaned[column] = parsed
        desc = f"Converted '{column}' to whole integer ({affected:,} valid value(s))."
    elif target_type == "date":
        parsed = parse_dates_safe(cleaned[column])
        affected = int(parsed.notna().sum())
        coerced = max(0, before_non_null - affected)
        cleaned[column] = parsed.dt.strftime(date_format)
        desc = f"Standardized '{column}' dates to '{date_format}' ({affected:,} valid" + (
            f", {coerced:,} invalid → blank)." if coerced else ")."
        )
    else:
        raise ValueError(f"Unsupported target type: {target_type}")

    return cleaned, _record_step(df, cleaned, step_number, "Convert Data Type", desc, affected)


def standardize_numeric_step(
    df: pd.DataFrame,
    columns: Sequence[str],
    decimals: int = 2,
    step_number: int = 1,
) -> Tuple[pd.DataFrame, CleaningStep]:
    """Strip currency symbols/commas and round selected columns cleanly."""
    cleaned = df.copy()
    affected = 0
    for col in columns:
        if col not in cleaned.columns or col in INTERNAL_META_COLS:
            continue
        parsed = to_numeric_safe(cleaned[col]).round(decimals)
        affected += int(parsed.notna().sum())
        cleaned[col] = parsed
    desc = f"Standardized numeric format ({decimals} decimals) for [{', '.join(columns)}]."
    return cleaned, _record_step(df, cleaned, step_number, "Standardize Numbers", desc, affected)


def filter_rows_step(
    df: pd.DataFrame,
    column: str,
    operator: str,  # "equals", "not_equals", "contains", "greater_than", "less_than", "not_empty"
    value: str = "",
    action: str = "keep",  # "keep" or "remove"
    step_number: int = 1,
    dry_run: bool = False,
) -> Tuple[pd.DataFrame, CleaningStep]:
    """Filter rows to keep or remove records matching a user-defined condition."""
    if column not in df.columns:
        raise ValueError(f"Column '{column}' not found.")

    s = df[column]
    if operator == "not_empty":
        match_mask = ~blank_mask_series(s)
    elif operator == "equals":
        match_mask = s.astype(str).str.strip().str.lower() == value.strip().lower()
    elif operator == "not_equals":
        match_mask = s.astype(str).str.strip().str.lower() != value.strip().lower()
    elif operator == "contains":
        match_mask = s.astype(str).str.lower().str.contains(value.strip().lower(), na=False, regex=False)
    elif operator == "greater_than":
        num = to_numeric_safe(s)
        match_mask = num > float(value)
    elif operator == "less_than":
        num = to_numeric_safe(s)
        match_mask = num < float(value)
    else:
        raise ValueError(f"Unsupported filter operator: {operator}")

    keep_mask = match_mask if action == "keep" else ~match_mask
    removed_count = int((~keep_mask).sum())
    desc = f"{'Kept' if action == 'keep' else 'Removed'} rows where '{column}' {operator} '{value}' ({removed_count:,} row(s) removed)."

    if dry_run:
        return df, _record_step(df, df.loc[keep_mask], step_number, "Filter Rows", desc, removed_count, True)

    cleaned = df.loc[keep_mask].reset_index(drop=True)
    return cleaned, _record_step(df, cleaned, step_number, "Filter Rows", desc, removed_count, True)
