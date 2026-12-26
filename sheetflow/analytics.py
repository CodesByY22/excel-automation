"""Accurate business analytics engine for SheetFlow.

Computes KPIs, period-over-period comparisons, filtered views, and chart-ready
breakdown tables without fabricating unavailable metrics.
"""

from __future__ import annotations

import calendar
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Sequence

import pandas as pd

from config import DEFAULT_LOW_STOCK_THRESHOLD, META_SOURCE_FILE
from sheetflow.mapping import ColumnMapping
from sheetflow.utils import blank_mask_series, parse_dates_safe, to_numeric_safe


@dataclass
class DashboardFilters:
    date_start: Optional[pd.Timestamp] = None
    date_end: Optional[pd.Timestamp] = None
    products: List[str] = field(default_factory=list)
    categories: List[str] = field(default_factory=list)
    customers: List[str] = field(default_factory=list)
    source_files: List[str] = field(default_factory=list)
    branches: List[str] = field(default_factory=list)
    payment_methods: List[str] = field(default_factory=list)

    @property
    def is_active(self) -> bool:
        return any(
            [
                self.date_start is not None,
                self.date_end is not None,
                self.products,
                self.categories,
                self.customers,
                self.source_files,
                self.branches,
                self.payment_methods,
            ]
        )

    def summary_labels(self) -> List[str]:
        """Human-readable list of active filter criteria for UI and Excel reports."""
        parts: List[str] = []
        if self.date_start is not None or self.date_end is not None:
            s = self.date_start.strftime("%Y-%m-%d") if self.date_start is not None else "start"
            e = self.date_end.strftime("%Y-%m-%d") if self.date_end is not None else "end"
            parts.append(f"Date: {s} to {e}")
        for label, vals in (
            ("Product", self.products),
            ("Category", self.categories),
            ("Customer", self.customers),
            ("Branch", self.branches),
            ("Payment Method", self.payment_methods),
            ("Source File", self.source_files),
        ):
            if vals:
                parts.append(f"{label}: {', '.join(vals)}")
        return parts


@dataclass
class PeriodComparison:
    current_period_label: str
    previous_period_label: str
    current_revenue: float
    previous_revenue: float
    change_amount: float
    change_pct: Optional[float]
    is_partial_period: bool = False
    comparison_note: str = ""
    matched_days: Optional[int] = None
    matched_prev_revenue: Optional[float] = None
    matched_change_pct: Optional[float] = None


@dataclass
class AnalyticsResult:
    """Complete, traceable analytics output built strictly from the active dataset."""

    kpis: Dict[str, Any]
    unavailable_metrics: Dict[str, str]
    revenue_source: str
    cost_source: str
    expense_source: str
    filtered_row_count: int
    total_row_count: int
    is_filtered: bool
    warnings: List[str] = field(default_factory=list)

    # Breakdown tables
    by_period: pd.DataFrame = field(default_factory=pd.DataFrame)
    by_product: pd.DataFrame = field(default_factory=pd.DataFrame)
    by_category: pd.DataFrame = field(default_factory=pd.DataFrame)
    by_customer: pd.DataFrame = field(default_factory=pd.DataFrame)
    by_payment_method: pd.DataFrame = field(default_factory=pd.DataFrame)
    by_branch_or_source: pd.DataFrame = field(default_factory=pd.DataFrame)
    profitability_by_product: pd.DataFrame = field(default_factory=pd.DataFrame)
    low_stock_df: pd.DataFrame = field(default_factory=pd.DataFrame)
    period_comparison: Optional[PeriodComparison] = None
    # Internal working slice used for traceable counts
    work_missing_revenue_count: int = 0
    work_negative_revenue_count: int = 0


def apply_dashboard_filters(
    df: pd.DataFrame,
    mapping: ColumnMapping,
    filters: DashboardFilters,
) -> pd.DataFrame:
    """Return a filtered copy of df based on active dashboard filters."""
    if df.empty or not filters.is_active:
        return df.copy()

    mask = pd.Series(True, index=df.index)

    if (filters.date_start is not None or filters.date_end is not None) and mapping.date and mapping.date in df.columns:
        parsed_dates = parse_dates_safe(df[mapping.date])
        if filters.date_start is not None:
            mask &= parsed_dates >= pd.Timestamp(filters.date_start)
        if filters.date_end is not None:
            mask &= parsed_dates <= pd.Timestamp(filters.date_end) + pd.Timedelta(days=1) - pd.Timedelta(seconds=1)

    pair_checks = [
        (mapping.product, filters.products),
        (mapping.category, filters.categories),
        (mapping.customer, filters.customers),
        (mapping.branch, filters.branches),
        (mapping.payment_method, filters.payment_methods),
    ]
    for col, allowed in pair_checks:
        if allowed and col and col in df.columns:
            mask &= df[col].astype(str).isin(allowed)

    if filters.source_files and META_SOURCE_FILE in df.columns:
        mask &= df[META_SOURCE_FILE].astype(str).isin(filters.source_files)
    elif filters.source_files and "Source File" in df.columns:
        mask &= df["Source File"].astype(str).isin(filters.source_files)

    return df.loc[mask].copy()


def _group_sales(
    work: pd.DataFrame,
    group_col: str,
    order_col: Optional[str],
    has_qty: bool,
    has_cost: bool,
    top_n: Optional[int] = None,
    label_name: Optional[str] = None,
) -> pd.DataFrame:
    col_out = label_name or group_col
    labels = work[group_col].where(~blank_mask_series(work[group_col]), "Unspecified").astype(str)
    has_paired = has_cost and ("_rev_paired" in work.columns) and ("_cost_paired" in work.columns)
    temp = pd.DataFrame(
        {
            col_out: labels,
            "_rev": work["_revenue"].fillna(0.0),
            "_qty": work["_qty"].fillna(0.0) if has_qty else 0.0,
            "_rev_paired": work["_rev_paired"] if has_paired else 0.0,
            "_cost_paired": work["_cost_paired"] if has_paired else 0.0,
        }
    )

    if order_col and order_col in work.columns:
        temp["_oid"] = work[order_col].astype(str)
        grouped = (
            temp.groupby(col_out, dropna=False)
            .agg(
                Orders=("_oid", "nunique"),
                Units_Sold=("_qty", "sum"),
                Total_Revenue=("_rev", "sum"),
                _Paired_Revenue=("_rev_paired", "sum"),
                Total_Cost=("_cost_paired", "sum"),
            )
            .reset_index()
        )
    else:
        grouped = (
            temp.groupby(col_out, dropna=False)
            .agg(
                Orders=("_rev", "size"),
                Units_Sold=("_qty", "sum"),
                Total_Revenue=("_rev", "sum"),
                _Paired_Revenue=("_rev_paired", "sum"),
                Total_Cost=("_cost_paired", "sum"),
            )
            .reset_index()
        )

    total_rev = float(grouped["Total_Revenue"].sum())
    grouped["Revenue Share %"] = (
        (grouped["Total_Revenue"] / total_rev * 100.0).round(2) if total_rev else 0.0
    )

    if has_cost:
        # Consistent policy: Gross Profit, Total Cost, and Gross Margin % use ONLY
        # rows with both Revenue and Cost present so breakdowns match KPI totals identically.
        grouped["Gross Profit"] = (grouped["_Paired_Revenue"] - grouped["Total_Cost"]).round(2)
        grouped["Gross Margin %"] = grouped.apply(
            lambda r: round(r["Gross Profit"] / r["_Paired_Revenue"] * 100.0, 2)
            if r["_Paired_Revenue"]
            else 0.0,
            axis=1,
        )
    else:
        grouped = grouped.drop(columns=["Total_Cost"])

    grouped = grouped.drop(columns=["_Paired_Revenue"])

    if not has_qty:
        grouped = grouped.drop(columns=["Units_Sold"])
    else:
        grouped["Units_Sold"] = grouped["Units_Sold"].round(2)
        grouped = grouped.rename(columns={"Units_Sold": "Units Sold"})

    if "Total_Cost" in grouped.columns:
        grouped["Total_Cost"] = grouped["Total_Cost"].round(2)
        grouped = grouped.rename(columns={"Total_Cost": "Total Cost"})

    grouped["Total_Revenue"] = grouped["Total_Revenue"].round(2)
    grouped = grouped.rename(columns={"Total_Revenue": "Total Revenue"})
    grouped = grouped.sort_values(by="Total Revenue", ascending=False).reset_index(drop=True)

    if top_n:
        grouped = grouped.head(top_n)
    return grouped


def compute_analytics(
    df: pd.DataFrame,
    mapping: ColumnMapping,
    period_freq: str = "Monthly",
    filters: Optional[DashboardFilters] = None,
    expenses_df: Optional[pd.DataFrame] = None,
    inventory_df: Optional[pd.DataFrame] = None,
    low_stock_threshold: int = DEFAULT_LOW_STOCK_THRESHOLD,
) -> AnalyticsResult:
    """Compute strictly factual business KPIs and breakdowns from the provided DataFrame."""
    warnings: List[str] = []
    unavailable: Dict[str, str] = {}
    total_rows = int(len(df))

    active_filters = filters or DashboardFilters()
    work = apply_dashboard_filters(df, mapping, active_filters)
    is_filtered = active_filters.is_active
    filtered_rows = int(len(work))

    if work.empty:
        return AnalyticsResult(
            kpis={"row_count": 0},
            unavailable_metrics={"All Metrics": "No records match the current filters or dataset is empty."},
            revenue_source="Unavailable",
            cost_source="Unavailable",
            expense_source="Unavailable",
            filtered_row_count=0,
            total_row_count=total_rows,
            is_filtered=is_filtered,
            warnings=["No rows available for analytics with the current selection."],
        )

    # --- Quantity ---
    has_qty = bool(mapping.quantity and mapping.quantity in work.columns)
    if has_qty:
        work["_qty"] = to_numeric_safe(work[mapping.quantity])
        bad_qty = int((~blank_mask_series(work[mapping.quantity]) & work["_qty"].isna()).sum())
        if bad_qty > 0:
            warnings.append(f"{bad_qty} non-numeric value(s) in '{mapping.quantity}' were excluded from quantity totals.")
    else:
        work["_qty"] = pd.Series(0.0, index=work.index)

    # --- Discount ---
    has_discount = bool(mapping.discount and mapping.discount in work.columns)
    discount_series = to_numeric_safe(work[mapping.discount]).fillna(0.0) if has_discount else pd.Series(0.0, index=work.index)

    # --- Revenue ---
    has_rev_col = bool(mapping.revenue and mapping.revenue in work.columns)
    has_price_col = bool(mapping.unit_price and mapping.unit_price in work.columns)
    if has_rev_col:
        work["_revenue"] = to_numeric_safe(work[mapping.revenue])
        bad_rev = int((~blank_mask_series(work[mapping.revenue]) & work["_revenue"].isna()).sum())
        if bad_rev > 0:
            warnings.append(f"{bad_rev} non-numeric value(s) in '{mapping.revenue}' were excluded from revenue totals.")
        revenue_source = f"Column: {mapping.revenue}"
    elif has_qty and has_price_col:
        price = to_numeric_safe(work[mapping.unit_price])
        work["_revenue"] = (work["_qty"] * price) - discount_series
        revenue_source = f"Calculated ({mapping.quantity} × {mapping.unit_price}" + (" − Discount)" if has_discount else ")")
        warnings.append(
            f"Revenue temporarily calculated from {revenue_source.replace('Calculated ', '')} without altering your data."
        )
    else:
        work["_revenue"] = pd.Series(float("nan"), index=work.index)
        revenue_source = "Unavailable"
        unavailable["Revenue / Sales KPIs"] = "Map a Revenue/Sales column (or Quantity + Unit Selling Price)."

    missing_rev_count = int(work["_revenue"].isna().sum()) if revenue_source != "Unavailable" else 0
    neg_rev_count = int((work["_revenue"] < 0).sum()) if revenue_source != "Unavailable" else 0

    total_revenue = float(work["_revenue"].fillna(0.0).sum()) if revenue_source != "Unavailable" else None
    total_units = float(work["_qty"].fillna(0.0).sum()) if has_qty else None

    if mapping.order_id and mapping.order_id in work.columns:
        non_blank_orders = work.loc[~blank_mask_series(work[mapping.order_id]), mapping.order_id].astype(str)
        total_orders = int(non_blank_orders.nunique())
        order_col = mapping.order_id
    else:
        total_orders = int(len(work))
        order_col = None

    avg_order_value = (
        round(total_revenue / total_orders, 2)
        if total_revenue is not None and total_orders > 0
        else None
    )

    unique_customers = None
    if mapping.customer and mapping.customer in work.columns:
        unique_customers = int(
            work.loc[~blank_mask_series(work[mapping.customer]), mapping.customer].astype(str).nunique()
        )
    else:
        unavailable["Unique Customers"] = "Map a Customer / Client column."

    # --- Cost & Gross Profit ---
    has_total_cost = bool(mapping.total_cost and mapping.total_cost in work.columns)
    has_unit_cost = bool(mapping.unit_cost and mapping.unit_cost in work.columns)
    has_cost = False
    cost_source = "Unavailable"
    gross_profit = None
    gross_margin_pct = None
    total_cost_val = None

    paired_profit_rows = None
    incomplete_profit_rows = None

    if revenue_source != "Unavailable":
        if has_total_cost:
            work["_cost"] = to_numeric_safe(work[mapping.total_cost])
            cost_source = f"Column: {mapping.total_cost}"
            has_cost = True
        elif has_unit_cost and has_qty:
            uc = to_numeric_safe(work[mapping.unit_cost])
            work["_cost"] = uc * work["_qty"]
            cost_source = f"Calculated ({mapping.unit_cost} × {mapping.quantity})"
            has_cost = True
        else:
            work["_cost"] = pd.Series(float("nan"), index=work.index)
            work["_rev_paired"] = pd.Series(0.0, index=work.index)
            work["_cost_paired"] = pd.Series(0.0, index=work.index)
            unavailable["Gross Profit & Margin"] = "Map Unit Purchase Cost (with Quantity) or Total Cost / COGS."

        if has_cost:
            valid_pair = work["_revenue"].notna() & work["_cost"].notna()
            work["_rev_paired"] = work["_revenue"].where(valid_pair, 0.0)
            work["_cost_paired"] = work["_cost"].where(valid_pair, 0.0)
            rev_for_profit = float(work.loc[valid_pair, "_revenue"].sum())
            total_cost_val = float(work.loc[valid_pair, "_cost"].sum())
            gross_profit = round(rev_for_profit - total_cost_val, 2)
            gross_margin_pct = round(gross_profit / rev_for_profit * 100.0, 2) if rev_for_profit else 0.0

            paired_profit_rows = int(valid_pair.sum())
            missing_cost_rows = int((work["_revenue"].notna() & work["_cost"].isna()).sum())
            missing_rev_with_cost_rows = int((work["_revenue"].isna() & work["_cost"].notna()).sum())
            incomplete_profit_rows = int((~valid_pair).sum())
            if incomplete_profit_rows > 0:
                reasons: list[str] = []
                if missing_rev_with_cost_rows > 0:
                    reasons.append(f"{missing_rev_with_cost_rows:,} missing revenue")
                if missing_cost_rows > 0:
                    reasons.append(f"{missing_cost_rows:,} missing cost")
                both_missing = incomplete_profit_rows - missing_cost_rows - missing_rev_with_cost_rows
                if both_missing > 0:
                    reasons.append(f"{both_missing:,} missing both")
                warnings.append(
                    f"Incomplete profit records: Gross Profit, Total Cost, and Margin use only the "
                    f"{paired_profit_rows:,} row(s) with both revenue and cost "
                    f"({incomplete_profit_rows:,} row(s) excluded: {', '.join(reasons)})."
                )
    else:
        work["_cost"] = pd.Series(float("nan"), index=work.index)
        work["_rev_paired"] = pd.Series(0.0, index=work.index)
        work["_cost_paired"] = pd.Series(0.0, index=work.index)

    # --- Operating Expenses & Net Profit ---
    expense_source = "Unavailable"
    expenses_scope = "unavailable"
    total_expenses = None
    net_profit = None
    if expenses_df is not None and not expenses_df.empty:
        # Prefer numeric amount/total columns; never accidentally match text columns like "Expense Date" or "Expense".
        exp_col = None
        ranked_keywords = (("amount", "total"), ("expense", "cost", "value"))
        for kw_group in ranked_keywords:
            for c in expenses_df.columns:
                low = str(c).lower()
                if "date" in low or "id" in low or "category" in low or "name" in low:
                    continue
                if any(k in low for k in kw_group):
                    parsed_candidate = to_numeric_safe(expenses_df[c])
                    if parsed_candidate.notna().any():
                        exp_col = c
                        break
            if exp_col:
                break
        if exp_col:
            total_expenses = round(float(to_numeric_safe(expenses_df[exp_col]).fillna(0.0).sum()), 2)
            expense_source = f"Separate Expenses dataset ({exp_col})"
            expenses_scope = "workspace_wide"
    elif mapping.expense and mapping.expense in work.columns:
        total_expenses = round(float(to_numeric_safe(work[mapping.expense]).fillna(0.0).sum()), 2)
        expense_source = f"Column: {mapping.expense}"
        expenses_scope = "row_level"

    # Never deduct company-wide expenses from a filtered sales subset.
    if gross_profit is not None and total_expenses is not None:
        if is_filtered and expenses_scope == "workspace_wide":
            net_profit = None
            unavailable["Net Profit"] = (
                "Unavailable on filtered views because company-wide operating expenses "
                f"({total_expenses:,.2f}) cannot be accurately allocated to the selected subset. "
                "Clear filters to view workspace Net Profit."
            )
        else:
            net_profit = round(gross_profit - total_expenses, 2)
    else:
        if total_expenses is None:
            unavailable["Net Profit"] = "Provide an Operating Expense column or separate Expenses dataset (distinct from Gross Profit)."
        else:
            unavailable["Net Profit"] = "Requires Gross Profit (cost data) in addition to Operating Expenses."

    # --- Outstanding Payments ---
    outstanding_payments = None
    unpaid_order_count = None
    if revenue_source != "Unavailable":
        if mapping.amount_paid and mapping.amount_paid in work.columns:
            paid = to_numeric_safe(work[mapping.amount_paid]).fillna(0.0)
            due = (work["_revenue"].fillna(0.0) - paid).clip(lower=0.0)
            outstanding_payments = round(float(due.sum()), 2)
            unpaid_order_count = int((due > 0.01).sum())
        elif mapping.payment_status and mapping.payment_status in work.columns:
            status_norm = work[mapping.payment_status].astype(str).str.strip().str.lower()
            unpaid_mask = status_norm.isin({"unpaid", "pending", "overdue", "due", "partial", "partially paid"})
            outstanding_payments = round(float(work.loc[unpaid_mask, "_revenue"].fillna(0.0).sum()), 2)
            unpaid_order_count = int(unpaid_mask.sum())
        else:
            unavailable["Outstanding Payments"] = "Map Amount Paid or Payment Status."
    else:
        unavailable["Outstanding Payments"] = "Requires Revenue and Amount Paid / Payment Status."

    # --- Low-Stock Products ---
    low_stock_count = None
    inventory_scope = "unavailable"
    low_stock_df = pd.DataFrame()
    inv_source = inventory_df if (inventory_df is not None and not inventory_df.empty) else None
    if inv_source is not None:
        stock_col = next(
            (c for c in inv_source.columns if any(k in str(c).lower() for k in ("stock", "on hand", "inventory", "qty"))),
            None,
        )
        prod_col = next(
            (c for c in inv_source.columns if any(k in str(c).lower() for k in ("product", "item", "sku"))),
            inv_source.columns[0] if len(inv_source.columns) else None,
        )
        if stock_col and prod_col:
            s_vals = to_numeric_safe(inv_source[stock_col])
            low_mask = s_vals.notna() & (s_vals <= low_stock_threshold)
            low_stock_df = inv_source.loc[low_mask].copy()
            low_stock_count = int(len(low_stock_df))
            inventory_scope = "workspace_wide"
    elif mapping.stock_on_hand and mapping.stock_on_hand in work.columns:
        s_vals = to_numeric_safe(work[mapping.stock_on_hand])
        low_mask = s_vals.notna() & (s_vals <= low_stock_threshold)
        cols_keep = [c for c in [mapping.product, mapping.category, mapping.stock_on_hand] if c and c in work.columns]
        low_stock_df = work.loc[low_mask, cols_keep].drop_duplicates().copy()
        low_stock_count = int(len(low_stock_df))
        inventory_scope = "row_level"
    else:
        unavailable["Low-Stock Products"] = "Upload an Inventory dataset or map a Stock on Hand column."

    # --- Breakdowns ---
    by_product = (
        _group_sales(work, mapping.product, order_col, has_qty, has_cost, top_n=25, label_name="Product")
        if mapping.product and mapping.product in work.columns and revenue_source != "Unavailable"
        else pd.DataFrame()
    )
    by_category = (
        _group_sales(work, mapping.category, order_col, has_qty, has_cost, label_name="Category")
        if mapping.category and mapping.category in work.columns and revenue_source != "Unavailable"
        else pd.DataFrame()
    )
    by_customer = (
        _group_sales(work, mapping.customer, order_col, has_qty, has_cost, top_n=25, label_name="Customer")
        if mapping.customer and mapping.customer in work.columns and revenue_source != "Unavailable"
        else pd.DataFrame()
    )
    by_payment = (
        _group_sales(work, mapping.payment_method, order_col, has_qty, False, label_name="Payment Method")
        if mapping.payment_method and mapping.payment_method in work.columns and revenue_source != "Unavailable"
        else pd.DataFrame()
    )
    branch_col = (
        mapping.branch
        if (mapping.branch and mapping.branch in work.columns)
        else (META_SOURCE_FILE if META_SOURCE_FILE in work.columns else ("Source File" if "Source File" in work.columns else None))
    )
    by_branch = (
        _group_sales(
            work,
            branch_col,
            order_col,
            has_qty,
            has_cost,
            label_name="Branch / Source",
        )
        if branch_col and revenue_source != "Unavailable"
        else pd.DataFrame()
    )

    profitability_by_product = by_product.copy() if (has_cost and not by_product.empty) else pd.DataFrame()

    best_product = (
        str(by_product.iloc[0]["Product"])
        if not by_product.empty
        else None
    )
    best_product_rev = (
        float(by_product.iloc[0]["Total Revenue"])
        if not by_product.empty
        else None
    )

    # --- Time Series & Comparable Period Analysis ---
    by_period = pd.DataFrame()
    date_start_str = "—"
    date_end_str = "—"
    period_comparison: Optional[PeriodComparison] = None

    if mapping.date and mapping.date in work.columns:
        parsed_dates = parse_dates_safe(work[mapping.date])
        valid_mask = parsed_dates.notna()
        invalid_dates = int((~blank_mask_series(work[mapping.date]) & ~valid_mask).sum())
        if invalid_dates > 0:
            warnings.append(f"{invalid_dates} invalid date value(s) in '{mapping.date}' were excluded from trends.")

        if valid_mask.any():
            valid_dates = parsed_dates.loc[valid_mask]
            date_start_str = valid_dates.min().strftime("%Y-%m-%d")
            date_end_str = valid_dates.max().strftime("%Y-%m-%d")

            if period_freq == "Daily":
                labels = valid_dates.dt.strftime("%Y-%m-%d")
            elif period_freq == "Weekly":
                labels = valid_dates.dt.to_period("W").apply(lambda p: p.start_time.strftime("%Y-%m-%d"))
            else:
                labels = valid_dates.dt.to_period("M").astype(str)

            p_df = pd.DataFrame(
                {
                    "Period": labels.values,
                    "_rev": work.loc[valid_mask, "_revenue"].fillna(0.0).values,
                    "_qty": work.loc[valid_mask, "_qty"].fillna(0.0).values if has_qty else 0.0,
                    "_rev_paired": work.loc[valid_mask, "_rev_paired"].values if has_cost else 0.0,
                    "_cost_paired": work.loc[valid_mask, "_cost_paired"].values if has_cost else 0.0,
                }
            )
            if order_col:
                p_df["_oid"] = work.loc[valid_mask, order_col].astype(str).values
                by_period = (
                    p_df.groupby("Period")
                    .agg(
                        Orders=("_oid", "nunique"),
                        Units_Sold=("_qty", "sum"),
                        Total_Revenue=("_rev", "sum"),
                        _Paired_Revenue=("_rev_paired", "sum"),
                        Total_Cost=("_cost_paired", "sum"),
                    )
                    .reset_index()
                )
            else:
                by_period = (
                    p_df.groupby("Period")
                    .agg(
                        Orders=("_rev", "size"),
                        Units_Sold=("_qty", "sum"),
                        Total_Revenue=("_rev", "sum"),
                        _Paired_Revenue=("_rev_paired", "sum"),
                        Total_Cost=("_cost_paired", "sum"),
                    )
                    .reset_index()
                )
            by_period = by_period.sort_values("Period").reset_index(drop=True)
            if has_cost:
                by_period["Gross Profit"] = (by_period["_Paired_Revenue"] - by_period["Total_Cost"]).round(2)
            by_period = by_period.drop(columns=["_Paired_Revenue", "Total_Cost"])
            if not has_qty:
                by_period = by_period.drop(columns=["Units_Sold"])
            else:
                by_period["Units_Sold"] = by_period["Units_Sold"].round(2)
                by_period = by_period.rename(columns={"Units_Sold": "Units Sold"})
            by_period["Total_Revenue"] = by_period["Total_Revenue"].round(2)
            by_period = by_period.rename(columns={"Total_Revenue": "Total Revenue"})

            # Comparable period comparison requires at least 2 distinct periods.
            if revenue_source != "Unavailable" and len(by_period) >= 2:
                prev_row = by_period.iloc[-2]
                curr_row = by_period.iloc[-1]
                prev_label = str(prev_row["Period"])
                curr_label = str(curr_row["Period"])
                prev_rev = float(prev_row["Total Revenue"])
                curr_rev = float(curr_row["Total Revenue"])
                diff = round(curr_rev - prev_rev, 2)
                pct = round((diff / prev_rev) * 100.0, 2) if prev_rev else None

                is_partial = False
                comp_note = ""
                matched_days: Optional[int] = None
                matched_prev_rev: Optional[float] = None
                matched_change_pct: Optional[float] = None

                if period_freq == "Monthly":
                    curr_dates = valid_dates.loc[labels == curr_label]
                    prev_dates = valid_dates.loc[labels == prev_label]
                    if not curr_dates.empty:
                        yr, mo = int(curr_dates.min().year), int(curr_dates.min().month)
                        days_in_curr_month = calendar.monthrange(yr, mo)[1]
                        max_day_curr = int(curr_dates.max().day)
                        min_day_curr = int(curr_dates.min().day)
                        if max_day_curr < days_in_curr_month or min_day_curr > 1:
                            is_partial = True
                            comp_note = (
                                f"Partial month: {curr_label} covers days {min_day_curr}–{max_day_curr} "
                                f"of {days_in_curr_month}"
                            )
                            # Compute day-matched comparison when previous month spans the same window.
                            if not prev_dates.empty:
                                prev_rev_series = work.loc[valid_mask, "_revenue"].fillna(0.0)
                                curr_mask = labels == curr_label
                                prev_match_mask = (labels == prev_label) & (valid_dates.dt.day <= max_day_curr)
                                if prev_match_mask.any():
                                    matched_days = max_day_curr
                                    matched_prev_rev = round(float(prev_rev_series.loc[prev_match_mask].sum()), 2)
                                    curr_match_rev = round(float(prev_rev_series.loc[curr_mask].sum()), 2)
                                    if matched_prev_rev:
                                        matched_change_pct = round(
                                            (curr_match_rev - matched_prev_rev) / matched_prev_rev * 100.0, 2
                                        )
                                        comp_note += (
                                            f" (like-for-like days 1–{max_day_curr}: "
                                            f"{'+' if matched_change_pct > 0 else ''}{matched_change_pct:.1f}% vs {prev_label})"
                                        )
                elif period_freq == "Weekly":
                    curr_dates = valid_dates.loc[labels == curr_label]
                    if not curr_dates.empty:
                        span_days = int((curr_dates.max() - curr_dates.min()).days) + 1
                        if span_days < 7:
                            is_partial = True
                            comp_note = f"Partial week: {curr_label} has data across {span_days} of 7 days"

                period_comparison = PeriodComparison(
                    current_period_label=curr_label,
                    previous_period_label=prev_label,
                    current_revenue=curr_rev,
                    previous_revenue=prev_rev,
                    change_amount=diff,
                    change_pct=pct,
                    is_partial_period=is_partial,
                    comparison_note=comp_note,
                    matched_days=matched_days,
                    matched_prev_revenue=matched_prev_rev,
                    matched_change_pct=matched_change_pct,
                )
    else:
        unavailable["Sales Trends"] = "Map a Date / Order Date column."

    if best_product is None:
        unavailable["Best-Selling Product"] = "Map a Product column and Revenue source."

    kpis = {
        "row_count": filtered_rows,
        "total_revenue": round(total_revenue, 2) if total_revenue is not None else None,
        "total_orders": total_orders,
        "total_units": round(total_units, 2) if total_units is not None else None,
        "avg_order_value": avg_order_value,
        "unique_customers": unique_customers,
        "best_selling_product": best_product,
        "best_selling_product_revenue": best_product_rev,
        "total_cost": round(total_cost_val, 2) if total_cost_val is not None else None,
        "gross_profit": gross_profit,
        "gross_margin_pct": gross_margin_pct,
        "paired_profit_rows": paired_profit_rows,
        "incomplete_profit_rows": incomplete_profit_rows,
        "total_expenses": total_expenses,
        "expenses_scope": expenses_scope,
        "net_profit": net_profit,
        "outstanding_payments": outstanding_payments,
        "unpaid_order_count": unpaid_order_count,
        "low_stock_count": low_stock_count,
        "inventory_scope": inventory_scope,
        "date_start": date_start_str,
        "date_end": date_end_str,
        "unspecified_customer_rows": int(
            blank_mask_series(work[mapping.customer]).sum()
        ) if (mapping.customer and mapping.customer in work.columns) else 0,
    }

    return AnalyticsResult(
        kpis=kpis,
        unavailable_metrics=unavailable,
        revenue_source=revenue_source,
        cost_source=cost_source,
        expense_source=expense_source,
        filtered_row_count=filtered_rows,
        total_row_count=total_rows,
        is_filtered=is_filtered,
        warnings=warnings,
        by_period=by_period,
        by_product=by_product,
        by_category=by_category,
        by_customer=by_customer,
        by_payment_method=by_payment,
        by_branch_or_source=by_branch,
        profitability_by_product=profitability_by_product,
        low_stock_df=low_stock_df,
        period_comparison=period_comparison,
        work_missing_revenue_count=missing_rev_count,
        work_negative_revenue_count=neg_rev_count,
    )
