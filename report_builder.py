"""Backward-compatible Excel report builder facade."""

from __future__ import annotations

from typing import Sequence

import pandas as pd

from sheetflow.analytics import AnalyticsResult
from sheetflow.cleaning import CleaningStep
from sheetflow.reports import ReportOptions, build_executive_report
from sheetflow.validation import DuplicateAnalysis, ValidationResult


def build_excel_report(
    merged_df: pd.DataFrame,
    raw_row_count: int,
    validation_results: Sequence[ValidationResult],
    missing_summary_df: pd.DataFrame,
    duplicates_df: pd.DataFrame,
    sales_summary,
    audit_log: Sequence[str],
    report_title: str = "Small Business Sales & Data Quality Report",
    currency_symbol: str = "$",
    include_duplicates_sheet: bool = True,
) -> bytes:
    symbol_to_code = {"₹": "INR", "$": "USD", "€": "EUR", "£": "GBP"}
    code = symbol_to_code.get(currency_symbol, "USD")

    analytics = AnalyticsResult(
        kpis=sales_summary.kpis if sales_summary else {"row_count": len(merged_df)},
        unavailable_metrics={},
        revenue_source=sales_summary.revenue_source if sales_summary else "Unavailable",
        cost_source="Unavailable",
        expense_source="Unavailable",
        filtered_row_count=len(merged_df),
        total_row_count=len(merged_df),
        is_filtered=False,
        warnings=sales_summary.warnings if sales_summary else [],
        by_period=sales_summary.by_period if sales_summary else pd.DataFrame(),
        by_category=sales_summary.by_category if sales_summary else pd.DataFrame(),
        by_product=sales_summary.by_product if sales_summary else pd.DataFrame(),
        by_branch_or_source=sales_summary.by_region if sales_summary else pd.DataFrame(),
        by_customer=sales_summary.by_customer if sales_summary else pd.DataFrame(),
    )

    dup_analysis = DuplicateAnalysis(
        exact_duplicate_extra_count=max(0, len(duplicates_df) // 2) if not duplicates_df.empty else 0,
        exact_duplicate_rows=duplicates_df,
    )
    history = [
        CleaningStep(
            step_number=i,
            operation="Audit Note",
            description=str(msg),
            affected_rows=0,
            before_rows=raw_row_count,
            after_rows=len(merged_df),
            before_cols=merged_df.shape[1],
            after_cols=merged_df.shape[1],
        )
        for i, msg in enumerate(audit_log, start=1)
    ]

    opts = ReportOptions(
        report_title=report_title,
        currency_code=code,
        include_duplicate_review=include_duplicates_sheet,
        include_cleaning_history=bool(history),
    )
    xlsx_bytes, _ = build_executive_report(
        active_df=merged_df,
        raw_row_count=raw_row_count,
        validation_results=validation_results,
        missing_summary_df=missing_summary_df,
        dup_analysis=dup_analysis,
        analytics=analytics,
        insights=[],
        cleaning_history=history,
        options=opts,
    )
    return xlsx_bytes
