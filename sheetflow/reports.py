"""Executive-grade OpenPyXL Excel report generator for SheetFlow.

Features:
- Executive Summary first sheet (title, business name, period, KPIs, quality, findings, charts)
- Detailed Data sheet formatted as a native Excel Table with autofilter & frozen header
- Conditional Sales Analysis, Product Performance, Customer Analysis, Trends, Data Quality,
  Duplicate Review, Cleaning History, and Validation Log sheets (no empty filler tabs)
- INR (Indian Rupee) and multi-currency Excel number formatting
- Spreadsheet formula-injection sanitization for untrusted text cells
- Print layout setup (landscape, fit-to-1-page-wide)
- Post-generation integrity verification via openpyxl.load_workbook before returning bytes
"""

from __future__ import annotations

import io
from dataclasses import dataclass, field
from datetime import datetime
from typing import Any, List, Optional, Sequence

import openpyxl
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from config import APP_NAME, DEFAULT_CURRENCY_CODE, EXCEL_COLORS
from sheetflow.analytics import AnalyticsResult
from sheetflow.cleaning import CleaningStep
from sheetflow.insights import BusinessInsight
from sheetflow.utils import (
    format_currency,
    get_business_columns,
    get_currency,
    is_blank_value,
    safe_sheet_name,
    sanitize_formula_text,
)
from sheetflow.validation import DuplicateAnalysis, ValidationResult


FONT_NAME = "Calibri"
THIN = Side(style="thin", color=EXCEL_COLORS["border"])
ACCENT_TOP = Side(style="medium", color=EXCEL_COLORS["accent"])
NAVY_MED = Side(style="medium", color=EXCEL_COLORS["primary"])
CELL_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
TOTAL_BORDER = Border(top=NAVY_MED, bottom=NAVY_MED, left=THIN, right=THIN)


@dataclass
class ReportOptions:
    report_title: str = "Business Data & Sales Report"
    business_name: str = ""
    currency_code: str = DEFAULT_CURRENCY_CODE
    include_charts: bool = True
    include_source_columns: bool = True
    include_executive_summary: bool = True
    include_detailed_data: bool = True
    include_sales_analysis: bool = True
    include_product_performance: bool = True
    include_customer_analysis: bool = True
    include_trends: bool = True
    include_data_quality: bool = True
    include_duplicate_review: bool = True
    include_cleaning_history: bool = True
    include_validation_log: bool = True
    duplicates_removed_flag: bool = False
    is_filtered_export: bool = False
    filter_summary: List[str] = field(default_factory=list)
    extra_notes: List[str] = field(default_factory=list)


def _excel_safe_value(value: Any) -> Any:
    """Convert numpy/pandas scalars to native Excel values and guard against formula injection."""
    if is_blank_value(value):
        return None
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime().replace(tzinfo=None)
    if hasattr(value, "item"):
        try:
            value = value.item()
        except Exception:
            value = str(value)
    if isinstance(value, str):
        return sanitize_formula_text(value)
    return value


def _column_number_format(col_name: str, series: Optional[pd.Series], currency_excel_fmt: str) -> Optional[str]:
    low = str(col_name).lower()
    if any(k in low for k in ("share %", "margin %", "missing %", "percent", "pct")):
        return '0.00"%"'
    if any(k in low for k in ("revenue", "price", "sales", "amount", "cost", "profit", "expense", "discount", "paid")):
        if not any(x in low for x in ("count", "orders", "qty", "units", "status", "method", "row")):
            if series is None or pd.api.types.is_numeric_dtype(series):
                return currency_excel_fmt
    if "date" in low or "timestamp" in low:
        if series is None or pd.api.types.is_datetime64_any_dtype(series):
            return "yyyy-mm-dd"
    if any(k in low for k in ("orders", "units", "qty", "quantity", "count", "non-missing", "rows")):
        if series is None or pd.api.types.is_numeric_dtype(series):
            return "#,##0"
    return None


def _configure_print(ws, landscape: bool = True) -> None:
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = 0.4
    ws.page_margins.right = 0.4
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5


def _auto_fit(ws, min_width: int = 12, max_width: int = 42, start_row: int = 1) -> None:
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        width = min_width
        for r in range(start_row, min(ws.max_row + 1, start_row + 200)):
            val = ws.cell(row=r, column=col_idx).value
            if val is None or (isinstance(val, str) and val.startswith("=")):
                continue
            text_len = max((len(line) for line in str(val).splitlines()), default=0)
            width = max(width, text_len + 3)
        ws.column_dimensions[letter].width = min(width, max_width)


def _write_banner(ws, title: str, subtitle: str, col_span: int = 6) -> None:
    span = max(col_span, 2)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    t_cell = ws.cell(row=1, column=1, value=sanitize_formula_text(title))
    t_cell.font = Font(name=FONT_NAME, size=17, bold=True, color=EXCEL_COLORS["white"])
    t_cell.fill = PatternFill("solid", fgColor=EXCEL_COLORS["primary"])
    t_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 34

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=span)
    s_cell = ws.cell(row=2, column=1, value=sanitize_formula_text(subtitle))
    s_cell.font = Font(name=FONT_NAME, size=10, italic=True, color=EXCEL_COLORS["slate"])
    s_cell.fill = PatternFill("solid", fgColor=EXCEL_COLORS["bg_muted"])
    s_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20


def _write_section_heading(ws, row: int, text: str, col: int = 1) -> int:
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = Font(name=FONT_NAME, size=12, bold=True, color=EXCEL_COLORS["primary"])
    ws.row_dimensions[row].height = 22
    return row + 1


def _write_styled_table(
    ws,
    df: pd.DataFrame,
    start_row: int,
    start_col: int = 1,
    currency_fmt: str = "$#,##0.00",
    header_color: str = EXCEL_COLORS["primary"],
    add_total_row: bool = False,
    as_excel_table: bool = False,
    table_name: str = "SheetFlowTable",
    freeze_below_header: bool = False,
) -> tuple[int, int]:
    """Write a formatted DataFrame table. Returns (header_row, last_row)."""
    if df.empty and df.shape[1] == 0:
        ws.cell(row=start_row, column=start_col, value="No records.").font = Font(
            name=FONT_NAME, italic=True, color=EXCEL_COLORS["slate"]
        )
        return start_row, start_row

    cols = list(df.columns)
    header_fill = PatternFill("solid", fgColor=header_color)
    alt_fill = PatternFill("solid", fgColor=EXCEL_COLORS["bg_subtle"])
    total_fill = PatternFill("solid", fgColor=EXCEL_COLORS["bg_muted"])

    # Header row
    for c_off, col_name in enumerate(cols):
        cell = ws.cell(row=start_row, column=start_col + c_off, value=sanitize_formula_text(str(col_name)))
        cell.font = Font(name=FONT_NAME, size=10, bold=True, color=EXCEL_COLORS["white"])
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CELL_BORDER
    ws.row_dimensions[start_row].height = 26

    col_fmts = [_column_number_format(c, df[c], currency_fmt) for c in cols]
    data_start = start_row + 1
    r = data_start

    for row_idx, row_vals in enumerate(df.itertuples(index=False, name=None)):
        use_alt = (row_idx % 2 == 1) and not as_excel_table
        for c_off, raw in enumerate(row_vals):
            val = _excel_safe_value(raw)
            cell = ws.cell(row=r, column=start_col + c_off, value=val)
            cell.font = Font(name=FONT_NAME, size=10, color="1E293B")
            cell.border = CELL_BORDER
            if use_alt:
                cell.fill = alt_fill
            fmt = col_fmts[c_off]
            if fmt:
                cell.number_format = fmt
            if isinstance(val, (int, float)):
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
        r += 1

    last_data_row = r - 1
    final_row = last_data_row

    if as_excel_table and last_data_row >= data_start:
        start_ltr = get_column_letter(start_col)
        end_ltr = get_column_letter(start_col + len(cols) - 1)
        tbl_ref = f"{start_ltr}{start_row}:{end_ltr}{last_data_row}"
        tbl = Table(displayName=table_name, ref=tbl_ref)
        tbl.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        ws.add_table(tbl)

    if add_total_row and last_data_row >= data_start:
        final_row = r
        lbl = ws.cell(row=final_row, column=start_col, value="Total")
        lbl.font = Font(name=FONT_NAME, size=10, bold=True, color=EXCEL_COLORS["primary"])
        lbl.fill = total_fill
        lbl.border = TOTAL_BORDER
        for c_off in range(1, len(cols)):
            col_name = cols[c_off]
            ltr = get_column_letter(start_col + c_off)
            cell = ws.cell(row=final_row, column=start_col + c_off)
            cell.fill = total_fill
            cell.border = TOTAL_BORDER
            cell.font = Font(name=FONT_NAME, size=10, bold=True, color=EXCEL_COLORS["primary"])
            if pd.api.types.is_numeric_dtype(df[col_name]) and "margin %" not in str(col_name).lower():
                cell.value = f"=SUM({ltr}{data_start}:{ltr}{last_data_row})"
                cell.alignment = Alignment(horizontal="right", vertical="center")
                if col_fmts[c_off]:
                    cell.number_format = col_fmts[c_off]
            else:
                cell.value = ""
        ws.row_dimensions[final_row].height = 22

    if freeze_below_header:
        ws.freeze_panes = f"A{start_row + 1}"

    return start_row, final_row


def _style_status_cell(cell) -> None:
    text = str(cell.value or "")
    if text in ("Valid", "Ready", "positive", "OK"):
        cell.fill = PatternFill("solid", fgColor=EXCEL_COLORS["ok_bg"])
        cell.font = Font(name=FONT_NAME, size=10, bold=True, color=EXCEL_COLORS["ok_text"])
    elif text in ("Warning", "Needs Review", "Review", "warning"):
        cell.fill = PatternFill("solid", fgColor=EXCEL_COLORS["warn_bg"])
        cell.font = Font(name=FONT_NAME, size=10, bold=True, color=EXCEL_COLORS["warn_text"])
    elif text in ("Error", "Skipped"):
        cell.fill = PatternFill("solid", fgColor=EXCEL_COLORS["err_bg"])
        cell.font = Font(name=FONT_NAME, size=10, bold=True, color=EXCEL_COLORS["err_text"])
    else:
        cell.fill = PatternFill("solid", fgColor=EXCEL_COLORS["info_bg"])
        cell.font = Font(name=FONT_NAME, size=10, bold=True, color=EXCEL_COLORS["info_text"])
    cell.alignment = Alignment(horizontal="center", vertical="center")


def _add_chart(
    ws,
    chart_type: str,
    title: str,
    hdr_row: int,
    last_data_row: int,
    value_col_idx: int,
    cat_col_idx: int,
    anchor_cell: str,
    currency_symbol: str,
    max_points: int = 12,
) -> None:
    if last_data_row - hdr_row < 2:
        return
    capped_end = min(last_data_row, hdr_row + max_points)
    data_ref = Reference(ws, min_col=value_col_idx, min_row=hdr_row, max_row=capped_end)
    cats_ref = Reference(ws, min_col=cat_col_idx, min_row=hdr_row + 1, max_row=capped_end)

    if chart_type == "line":
        chart = LineChart()
    else:
        chart = BarChart()
        chart.type = "col"

    chart.title = title
    chart.style = 10
    chart.legend = None
    chart.y_axis.title = f"Amount ({currency_symbol})"
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    if chart.series:
        chart.series[0].graphicalProperties.solidFill = EXCEL_COLORS["accent"]
    chart.width = 16
    chart.height = 8.5
    ws.add_chart(chart, anchor_cell)


def validate_generated_workbook(xlsx_bytes: bytes) -> tuple[bool, list[str], str]:
    """Reload generated workbook bytes in memory to verify structural integrity."""
    try:
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=False)
        sheets = list(wb.sheetnames)
        if not sheets:
            return False, [], "Generated workbook contains no worksheets."
        return True, sheets, ""
    except Exception as exc:
        return False, [], f"Generated Excel file failed validation: {exc}"


def build_executive_report(
    active_df: pd.DataFrame,
    raw_row_count: int,
    validation_results: Sequence[ValidationResult],
    missing_summary_df: pd.DataFrame,
    dup_analysis: DuplicateAnalysis,
    analytics: AnalyticsResult,
    insights: Sequence[BusinessInsight],
    cleaning_history: Sequence[CleaningStep],
    options: ReportOptions,
) -> tuple[bytes, list[str]]:
    """Build a polished multi-sheet Excel report and validate it before returning."""
    currency = get_currency(options.currency_code)
    wb = Workbook()
    # Remove default sheet; we create sheets strictly based on options & available data.
    wb.remove(wb.active)

    generated_ts = datetime.now().strftime("%Y-%m-%d %H:%M")
    period_str = (
        f"{analytics.kpis.get('date_start')} to {analytics.kpis.get('date_end')}"
        if analytics.kpis.get("date_start") not in (None, "—")
        else "All available records"
    )
    subtitle_parts = []
    if options.business_name.strip():
        subtitle_parts.append(options.business_name.strip())
    subtitle_parts.extend([f"Period: {period_str}", f"Generated: {generated_ts}", f"Currency: {currency.code}"])
    if options.is_filtered_export:
        subtitle_parts.append("Filtered view")
    subtitle = "  |  ".join(subtitle_parts)

    # --- 1. Executive Summary ---
    if options.include_executive_summary:
        ws = wb.create_sheet(safe_sheet_name("Executive Summary"))
        ws.views.sheetView[0].showGridLines = False
        _configure_print(ws, landscape=True)
        _write_banner(ws, options.report_title, subtitle, col_span=6)

        r = 4
        r = _write_section_heading(ws, r, "Key Business Metrics")
        kpis = analytics.kpis
        kpi_cards: list[tuple[str, Any, Optional[str]]] = []
        if kpis.get("total_revenue") is not None:
            kpi_cards.append(("Total Revenue", kpis["total_revenue"], currency.excel_format))
        kpi_cards.append(("Total Orders / Records", kpis.get("total_orders", len(active_df)), "#,##0"))
        if kpis.get("avg_order_value") is not None:
            kpi_cards.append(("Average Order Value", kpis["avg_order_value"], currency.excel_format))
        if kpis.get("total_units") is not None:
            kpi_cards.append(("Total Units Sold", kpis["total_units"], "#,##0"))
        if kpis.get("gross_profit") is not None:
            kpi_cards.append(("Gross Profit", kpis["gross_profit"], currency.excel_format))
        if kpis.get("gross_margin_pct") is not None:
            kpi_cards.append(("Gross Margin %", kpis["gross_margin_pct"], '0.00"%"'))
        if kpis.get("net_profit") is not None:
            kpi_cards.append(("Net Profit", kpis["net_profit"], currency.excel_format))
        if kpis.get("outstanding_payments") is not None:
            kpi_cards.append(("Outstanding Payments", kpis["outstanding_payments"], currency.excel_format))
        if kpis.get("unique_customers") is not None:
            kpi_cards.append(("Unique Customers", kpis["unique_customers"], "#,##0"))

        for i, (label, val, num_fmt) in enumerate(kpi_cards[:9]):
            card_r = r + (i // 3) * 3
            card_c = 1 + (i % 3) * 2
            ws.merge_cells(start_row=card_r, start_column=card_c, end_row=card_r, end_column=card_c + 1)
            ws.merge_cells(start_row=card_r + 1, start_column=card_c, end_row=card_r + 1, end_column=card_c + 1)

            lc = ws.cell(row=card_r, column=card_c, value=label)
            lc.font = Font(name=FONT_NAME, size=9, bold=True, color=EXCEL_COLORS["slate"])
            lc.fill = PatternFill("solid", fgColor=EXCEL_COLORS["bg_subtle"])
            lc.alignment = Alignment(horizontal="center", vertical="center")
            lc.border = Border(top=ACCENT_TOP, left=THIN, right=THIN)
            ws.cell(row=card_r, column=card_c + 1).border = Border(top=ACCENT_TOP, right=THIN)

            vc = ws.cell(row=card_r + 1, column=card_c, value=_excel_safe_value(val))
            vc.font = Font(name=FONT_NAME, size=14, bold=True, color=EXCEL_COLORS["primary"])
            vc.fill = PatternFill("solid", fgColor=EXCEL_COLORS["white"])
            vc.alignment = Alignment(horizontal="center", vertical="center")
            vc.border = Border(bottom=THIN, left=THIN, right=THIN)
            ws.cell(row=card_r + 1, column=card_c + 1).border = Border(bottom=THIN, right=THIN)
            if num_fmt:
                vc.number_format = num_fmt

            ws.row_dimensions[card_r].height = 18
            ws.row_dimensions[card_r + 1].height = 28
            ws.row_dimensions[card_r + 2].height = 8

        r += ((min(len(kpi_cards), 9) + 2) // 3) * 3 + 1

        # Data Quality Snapshot
        r = _write_section_heading(ws, r, "Data Quality & Integrity Summary")
        dup_status = "Removed by user" if options.duplicates_removed_flag else "Retained (not removed)"
        total_missing = int(missing_summary_df["Missing Count"].sum()) if not missing_summary_df.empty else 0
        quality_rows = [
            {"Item": "Original Imported Rows", "Value": raw_row_count},
            {"Item": "Rows Included in This Report", "Value": len(active_df)},
            {"Item": "Files Processed", "Value": len(validation_results)},
            {"Item": "Cleaning Steps Applied", "Value": len(cleaning_history)},
            {"Item": "Duplicate Records Status", "Value": dup_status},
            {"Item": "Exact Duplicate Rows Currently in Data", "Value": dup_analysis.exact_duplicate_extra_count},
            {"Item": "Missing / Blank Cells", "Value": total_missing},
            {"Item": "Dataset Scope", "Value": "Filtered Subset" if options.is_filtered_export else "Complete Active Dataset"},
        ]
        if options.is_filtered_export and options.filter_summary:
            quality_rows.append({"Item": "Active Filters", "Value": "; ".join(options.filter_summary)})
        if options.is_filtered_export and (
            analytics.kpis.get("expenses_scope") == "workspace_wide"
            or analytics.kpis.get("inventory_scope") == "workspace_wide"
        ):
            quality_rows.append(
                {
                    "Item": "Scope Note",
                    "Value": "Expenses and inventory datasets are workspace-wide and not filtered by sales criteria.",
                }
            )
        incomplete_profit = analytics.kpis.get("incomplete_profit_rows") or 0
        if incomplete_profit > 0:
            paired_profit = analytics.kpis.get("paired_profit_rows") or 0
            quality_rows.append(
                {
                    "Item": "Gross Profit Policy",
                    "Value": (
                        f"Calculated consistently on {paired_profit:,} paired row(s) with both revenue and cost "
                        f"({incomplete_profit:,} incomplete row(s) excluded across KPIs and all breakdowns)."
                    ),
                }
            )
        quality_df = pd.DataFrame(quality_rows)
        _, q_end = _write_styled_table(ws, quality_df, start_row=r, start_col=1, header_color=EXCEL_COLORS["accent"])
        r = q_end + 2

        # Key Findings
        if insights:
            r = _write_section_heading(ws, r, "Key Findings")
            findings_df = pd.DataFrame(
                [
                    {
                        "Category": ins.category,
                        "Level": ins.severity.title(),
                        "Observation": ins.headline,
                        "Supporting Evidence": ins.evidence,
                    }
                    for ins in insights[:10]
                ]
            )
            f_hdr, f_end = _write_styled_table(ws, findings_df, start_row=r, start_col=1, header_color=EXCEL_COLORS["primary"])
            for rr in range(f_hdr + 1, f_end + 1):
                _style_status_cell(ws.cell(row=rr, column=2))
            r = f_end + 2

        # Unavailable Metrics Explanation
        if analytics.unavailable_metrics:
            r = _write_section_heading(ws, r, "Metrics Not Available From Current Data")
            unav_df = pd.DataFrame(
                [{"Metric": k, "Why Unavailable": v} for k, v in analytics.unavailable_metrics.items()]
            )
            _, u_end = _write_styled_table(ws, unav_df, start_row=r, start_col=1, header_color=EXCEL_COLORS["slate"])
            r = u_end + 2

        # Footer note
        ws.cell(
            row=r,
            column=1,
            value=f"Report generated by {APP_NAME} using session-based processing (no external APIs).",
        ).font = Font(name=FONT_NAME, size=9, italic=True, color=EXCEL_COLORS["slate"])

        for col_ltr, w in [("A", 30), ("B", 20), ("C", 22), ("D", 22), ("E", 22), ("F", 34)]:
            ws.column_dimensions[col_ltr].width = w

    # --- 2. Detailed Data ---
    if options.include_detailed_data and not active_df.empty:
        ws = wb.create_sheet(safe_sheet_name("Detailed Data"))
        _configure_print(ws, landscape=True)
        export_cols = get_business_columns(active_df)
        detail_df = active_df[export_cols].copy()
        if options.include_source_columns:
            from config import META_SOURCE_FILE, META_SOURCE_SHEET
            if META_SOURCE_FILE in active_df.columns and "Source File" not in detail_df.columns:
                detail_df["Source File"] = active_df[META_SOURCE_FILE]
            if META_SOURCE_SHEET in active_df.columns and "Source Sheet" not in detail_df.columns:
                detail_df["Source Sheet"] = active_df[META_SOURCE_SHEET]

        _write_styled_table(
            ws,
            detail_df,
            start_row=1,
            start_col=1,
            currency_fmt=currency.excel_format,
            header_color=EXCEL_COLORS["primary"],
            as_excel_table=len(detail_df) > 0,
            table_name="SheetFlowDetailedData",
            freeze_below_header=True,
        )
        _auto_fit(ws, max_width=40)

    # --- 3. Sales Analysis ---
    if options.include_sales_analysis and analytics.revenue_source != "Unavailable":
        sections = [
            ("Sales by Category", analytics.by_category, "bar"),
            ("Sales by Branch / Source", analytics.by_branch_or_source, "bar"),
            ("Sales by Payment Method", analytics.by_payment_method, "bar"),
        ]
        non_empty_sections = [s for s in sections if not s[1].empty]
        if non_empty_sections:
            ws = wb.create_sheet(safe_sheet_name("Sales Analysis"))
            ws.views.sheetView[0].showGridLines = False
            _configure_print(ws, landscape=True)
            _write_banner(ws, "Sales Analysis", f"Revenue source: {analytics.revenue_source}  |  {subtitle}", col_span=7)
            r = 4
            for sec_title, sec_df, chart_kind in non_empty_sections:
                r = _write_section_heading(ws, r, sec_title)
                hdr, end_r = _write_styled_table(
                    ws,
                    sec_df,
                    start_row=r,
                    currency_fmt=currency.excel_format,
                    header_color=EXCEL_COLORS["accent"],
                    add_total_row=True,
                )
                if options.include_charts and "Total Revenue" in sec_df.columns and len(sec_df) >= 2:
                    rev_idx = list(sec_df.columns).index("Total Revenue") + 1
                    anchor = f"{get_column_letter(sec_df.shape[1] + 2)}{hdr}"
                    _add_chart(ws, chart_kind, sec_title, hdr, end_r - 1, rev_idx, 1, anchor, currency.symbol)
                r = max(end_r + 3, hdr + 16 if (options.include_charts and len(sec_df) >= 2) else end_r + 3)
            _auto_fit(ws, max_width=34, start_row=4)

    # --- 4. Product Performance ---
    if options.include_product_performance and not analytics.by_product.empty:
        ws = wb.create_sheet(safe_sheet_name("Product Performance"))
        ws.views.sheetView[0].showGridLines = False
        _configure_print(ws, landscape=True)
        _write_banner(ws, "Product Performance", subtitle, col_span=max(analytics.by_product.shape[1], 5))
        hdr, end_r = _write_styled_table(
            ws,
            analytics.by_product,
            start_row=4,
            currency_fmt=currency.excel_format,
            header_color=EXCEL_COLORS["primary"],
            add_total_row=True,
            freeze_below_header=True,
        )
        if options.include_charts and "Total Revenue" in analytics.by_product.columns and len(analytics.by_product) >= 2:
            rev_idx = list(analytics.by_product.columns).index("Total Revenue") + 1
            anchor = f"{get_column_letter(analytics.by_product.shape[1] + 2)}4"
            _add_chart(ws, "bar", "Top Products by Revenue", hdr, end_r - 1, rev_idx, 1, anchor, currency.symbol, max_points=10)
        _auto_fit(ws, max_width=36, start_row=4)

    # --- 5. Customer Analysis ---
    if options.include_customer_analysis and not analytics.by_customer.empty:
        ws = wb.create_sheet(safe_sheet_name("Customer Analysis"))
        ws.views.sheetView[0].showGridLines = False
        _configure_print(ws, landscape=True)
        _write_banner(ws, "Customer Analysis", subtitle, col_span=max(analytics.by_customer.shape[1], 5))
        hdr, end_r = _write_styled_table(
            ws,
            analytics.by_customer,
            start_row=4,
            currency_fmt=currency.excel_format,
            header_color=EXCEL_COLORS["blue"],
            add_total_row=True,
            freeze_below_header=True,
        )
        if options.include_charts and "Total Revenue" in analytics.by_customer.columns and len(analytics.by_customer) >= 2:
            rev_idx = list(analytics.by_customer.columns).index("Total Revenue") + 1
            anchor = f"{get_column_letter(analytics.by_customer.shape[1] + 2)}4"
            _add_chart(ws, "bar", "Top Customers by Revenue", hdr, end_r - 1, rev_idx, 1, anchor, currency.symbol, max_points=10)
        _auto_fit(ws, max_width=36, start_row=4)

    # --- 6. Sales Trends ---
    if options.include_trends and not analytics.by_period.empty:
        ws = wb.create_sheet(safe_sheet_name("Sales Trends"))
        ws.views.sheetView[0].showGridLines = False
        _configure_print(ws, landscape=True)
        _write_banner(ws, "Sales Trends Over Time", subtitle, col_span=max(analytics.by_period.shape[1], 5))
        hdr, end_r = _write_styled_table(
            ws,
            analytics.by_period,
            start_row=4,
            currency_fmt=currency.excel_format,
            header_color=EXCEL_COLORS["accent"],
            add_total_row=True,
            freeze_below_header=True,
        )
        if options.include_charts and "Total Revenue" in analytics.by_period.columns and len(analytics.by_period) >= 2:
            rev_idx = list(analytics.by_period.columns).index("Total Revenue") + 1
            anchor = f"{get_column_letter(analytics.by_period.shape[1] + 2)}4"
            _add_chart(ws, "line", "Revenue Trend", hdr, end_r - 1, rev_idx, 1, anchor, currency.symbol, max_points=36)
        _auto_fit(ws, max_width=30, start_row=4)

    # --- 7. Data Quality ---
    if options.include_data_quality and not missing_summary_df.empty:
        ws = wb.create_sheet(safe_sheet_name("Data Quality"))
        ws.views.sheetView[0].showGridLines = False
        _configure_print(ws, landscape=True)
        _write_banner(ws, "Data Quality & Missing Values", "Per-column completeness inspection (read-only audit).", col_span=6)
        hdr, end_r = _write_styled_table(
            ws,
            missing_summary_df,
            start_row=4,
            currency_fmt=currency.excel_format,
            header_color=EXCEL_COLORS["primary"],
            freeze_below_header=True,
        )
        if "Missing Count" in missing_summary_df.columns and end_r > hdr:
            miss_idx = list(missing_summary_df.columns).index("Missing Count") + 1
            miss_ltr = get_column_letter(miss_idx)
            rng = f"{miss_ltr}{hdr + 1}:{miss_ltr}{end_r}"
            ws.conditional_formatting.add(
                rng,
                CellIsRule(
                    operator="greaterThan",
                    formula=["0"],
                    fill=PatternFill("solid", fgColor=EXCEL_COLORS["warn_bg"]),
                    font=Font(name=FONT_NAME, bold=True, color=EXCEL_COLORS["warn_text"]),
                ),
            )
        _auto_fit(ws, max_width=40, start_row=4)

    # --- 8. Duplicate Review (only when duplicates/multi-line orders exist) ---
    if options.include_duplicate_review and not dup_analysis.exact_duplicate_rows.empty:
        ws = wb.create_sheet(safe_sheet_name("Duplicate Review"))
        _configure_print(ws, landscape=True)
        dup_cols = get_business_columns(dup_analysis.exact_duplicate_rows)
        dup_df = dup_analysis.exact_duplicate_rows[dup_cols].copy()
        _write_styled_table(
            ws,
            dup_df,
            start_row=1,
            currency_fmt=currency.excel_format,
            header_color=EXCEL_COLORS["accent_dark"],
            as_excel_table=len(dup_df) > 0,
            table_name="SheetFlowDuplicateReview",
            freeze_below_header=True,
        )
        _auto_fit(ws, max_width=38)

    # --- 9. Cleaning History ---
    if options.include_cleaning_history and cleaning_history:
        ws = wb.create_sheet(safe_sheet_name("Cleaning History"))
        ws.views.sheetView[0].showGridLines = False
        _configure_print(ws, landscape=True)
        _write_banner(ws, "Cleaning & Transformation History", "Audit trail of every user-approved change.", col_span=6)
        hist_df = pd.DataFrame(
            [
                {
                    "Step": s.step_number,
                    "Timestamp": s.timestamp,
                    "Operation": s.operation,
                    "Affected": s.affected_rows,
                    "Rows (Before → After)": f"{s.before_rows:,} → {s.after_rows:,}",
                    "Details": s.description,
                }
                for s in cleaning_history
            ]
        )
        _write_styled_table(ws, hist_df, start_row=4, header_color=EXCEL_COLORS["primary"], freeze_below_header=True)
        _auto_fit(ws, max_width=52, start_row=4)

    # --- 10. Validation Log ---
    if options.include_validation_log and validation_results:
        ws = wb.create_sheet(safe_sheet_name("Validation Log"))
        ws.views.sheetView[0].showGridLines = False
        _configure_print(ws, landscape=True)
        _write_banner(ws, "File Validation Log", "Ingestion and schema checks performed on uploaded files.", col_span=7)
        v_df = pd.DataFrame(
            [
                {
                    "File Name": v.source_name,
                    "Sheet": v.sheet_name or "CSV",
                    "Status": v.friendly_status,
                    "Size": v.file_size_display,
                    "Rows": v.row_count,
                    "Columns": v.col_count,
                    "Details": "; ".join(v.notes + v.info_notes) if (v.notes or v.info_notes) else "Loaded cleanly.",
                }
                for v in validation_results
            ]
        )
        hdr, end_r = _write_styled_table(ws, v_df, start_row=4, header_color=EXCEL_COLORS["primary"], freeze_below_header=True)
        for rr in range(hdr + 1, end_r + 1):
            _style_status_cell(ws.cell(row=rr, column=3))
        _auto_fit(ws, max_width=52, start_row=4)

    if not wb.sheetnames:
        raise ValueError("Select at least one worksheet with available data to export.")

    buf = io.BytesIO()
    wb.save(buf)
    xlsx_bytes = buf.getvalue()

    ok, verified_sheets, err_msg = validate_generated_workbook(xlsx_bytes)
    if not ok:
        raise ValueError(err_msg)
    return xlsx_bytes, verified_sheets


def build_simple_excel_dataset(
    df: pd.DataFrame,
    currency_code: str = DEFAULT_CURRENCY_CODE,
    include_source_columns: bool = True,
) -> tuple[bytes, list[str]]:
    """Export just the cleaned/active dataset as a formatted Excel table."""
    from config import META_SOURCE_FILE, META_SOURCE_SHEET

    currency = get_currency(currency_code)
    wb = Workbook()
    ws = wb.active
    ws.title = "Dataset"
    _configure_print(ws, landscape=True)

    cols = get_business_columns(df)
    export_df = df[cols].copy()
    if include_source_columns:
        if META_SOURCE_FILE in df.columns and "Source File" not in export_df.columns:
            export_df["Source File"] = df[META_SOURCE_FILE]
        if META_SOURCE_SHEET in df.columns and "Source Sheet" not in export_df.columns:
            export_df["Source Sheet"] = df[META_SOURCE_SHEET]

    _write_styled_table(
        ws,
        export_df,
        start_row=1,
        currency_fmt=currency.excel_format,
        header_color=EXCEL_COLORS["primary"],
        as_excel_table=len(export_df) > 0,
        table_name="SheetFlowCleanedDataset",
        freeze_below_header=True,
    )
    _auto_fit(ws, max_width=40)

    buf = io.BytesIO()
    wb.save(buf)
    raw = buf.getvalue()
    ok, sheets, err = validate_generated_workbook(raw)
    if not ok:
        raise ValueError(err)
    return raw, sheets
