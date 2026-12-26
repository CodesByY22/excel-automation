"""Backward-compatible facade re-exporting SheetFlow core functions.

New code should import directly from the `sheetflow` package.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any, List, Optional, Sequence

import pandas as pd

from config import SUPPORTED_EXTENSIONS as _EXTS
from sheetflow.analytics import AnalyticsResult, compute_analytics
from sheetflow.cleaning import (
    handle_missing_values_step,
    remove_duplicates_step,
    trim_whitespace_step,
)
from sheetflow.ingestion import (
    LoadedTable,
    get_excel_sheet_names,
    load_uploaded_file,
    merge_tables as _merge_tables,
)
from sheetflow.mapping import ColumnMapping, build_default_mapping
from sheetflow.utils import prepare_df_for_display
from sheetflow.validation import (
    ValidationResult,
    inspect_duplicates as _inspect_duplicates,
    inspect_missing_values,
    validate_tables,
)

SUPPORTED_EXTENSIONS = set(_EXTS)


@dataclass
class CleaningOptions:
    normalize_headers: bool = False
    trim_whitespace: bool = False
    remove_duplicates: bool = False
    duplicate_subset: Optional[List[str]] = None
    duplicate_keep: str = "first"
    missing_strategy: str = "keep"
    missing_columns: Optional[List[str]] = None
    fill_text_value: str = "Not Provided"


@dataclass
class SalesColumnMapping:
    date: Optional[str] = None
    order_id: Optional[str] = None
    product: Optional[str] = None
    category: Optional[str] = None
    region: Optional[str] = None
    customer: Optional[str] = None
    quantity: Optional[str] = None
    unit_price: Optional[str] = None
    revenue: Optional[str] = None


@dataclass
class SalesSummaryResult:
    kpis: dict[str, Any]
    revenue_source: str
    by_period: pd.DataFrame
    by_category: pd.DataFrame
    by_product: pd.DataFrame
    by_region: pd.DataFrame
    by_customer: pd.DataFrame
    warnings: List[str]


def merge_tables(
    tables: Sequence[LoadedTable],
    include_all_columns: bool = True,
    add_source_column: bool = False,
    normalize_headers: bool = False,
    reference_columns: Optional[Sequence[str]] = None,
) -> tuple[pd.DataFrame, list[str]]:
    return _merge_tables(
        tables,
        include_all_columns=include_all_columns,
        normalize_headers=normalize_headers,
        reference_columns=reference_columns,
        attach_source_metadata=False,
        add_visible_source_column=add_source_column,
    )


def inspect_duplicates(
    df: pd.DataFrame,
    subset: Optional[Sequence[str]] = None,
) -> tuple[pd.DataFrame, int]:
    analysis = _inspect_duplicates(df, subset=subset)
    return analysis.exact_duplicate_rows, analysis.exact_duplicate_extra_count


def apply_cleaning_operations(
    df: pd.DataFrame,
    options: CleaningOptions,
) -> tuple[pd.DataFrame, pd.DataFrame, list[str]]:
    cleaned = df.copy()
    removed = pd.DataFrame(columns=df.columns)
    log: list[str] = []

    if df.empty:
        return cleaned, removed, ["Dataset is empty; no cleaning operations applied."]

    if options.trim_whitespace:
        cleaned, step = trim_whitespace_step(cleaned, step_number=len(log) + 1)
        log.append(step.description)

    if options.remove_duplicates:
        cleaned, removed, step = remove_duplicates_step(
            cleaned, subset=options.duplicate_subset, keep=options.duplicate_keep, step_number=len(log) + 1
        )
        log.append(step.description)

    if options.missing_strategy == "drop_rows":
        cleaned, step = handle_missing_values_step(
            cleaned, strategy="drop_rows", columns=options.missing_columns, step_number=len(log) + 1
        )
        log.append(step.description)
    elif options.missing_strategy == "fill_text":
        cleaned, step = handle_missing_values_step(
            cleaned,
            strategy="fill_text",
            columns=options.missing_columns,
            fill_value=options.fill_text_value,
            step_number=len(log) + 1,
        )
        log.append(step.description)
    elif options.missing_strategy == "fill_zero_numeric":
        cleaned, step = handle_missing_values_step(
            cleaned, strategy="fill_zero", columns=options.missing_columns, step_number=len(log) + 1
        )
        log.append(step.description)

    if not log:
        log.append("No cleaning operations applied — original data preserved.")
    return cleaned, removed, log


def detect_sales_columns(columns: Sequence[str]) -> SalesColumnMapping:
    m = build_default_mapping(columns)
    return SalesColumnMapping(
        date=m.date,
        order_id=m.order_id,
        product=m.product,
        category=m.category,
        region=m.branch,
        customer=m.customer,
        quantity=m.quantity,
        unit_price=m.unit_price,
        revenue=m.revenue,
    )


def compute_sales_summary(
    df: pd.DataFrame,
    mapping: SalesColumnMapping,
    period_freq: str = "Monthly",
) -> SalesSummaryResult:
    cm = ColumnMapping(
        values={
            "date": mapping.date,
            "order_id": mapping.order_id,
            "product": mapping.product,
            "category": mapping.category,
            "branch": mapping.region,
            "customer": mapping.customer,
            "quantity": mapping.quantity,
            "unit_price": mapping.unit_price,
            "revenue": mapping.revenue,
        }
    )
    res: AnalyticsResult = compute_analytics(df, cm, period_freq=period_freq)
    return SalesSummaryResult(
        kpis=res.kpis,
        revenue_source=res.revenue_source,
        by_period=res.by_period,
        by_category=res.by_category,
        by_product=res.by_product,
        by_region=res.by_branch_or_source,
        by_customer=res.by_customer,
        warnings=res.warnings,
    )


__all__ = [
    "SUPPORTED_EXTENSIONS",
    "LoadedTable",
    "ValidationResult",
    "CleaningOptions",
    "SalesColumnMapping",
    "SalesSummaryResult",
    "get_excel_sheet_names",
    "load_uploaded_file",
    "validate_tables",
    "merge_tables",
    "inspect_missing_values",
    "inspect_duplicates",
    "apply_cleaning_operations",
    "detect_sales_columns",
    "compute_sales_summary",
    "prepare_df_for_display",
]
