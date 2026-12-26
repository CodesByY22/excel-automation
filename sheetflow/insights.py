"""Deterministic, traceable business insights generator for SheetFlow.

No external AI APIs are used. Every observation is computed directly from
the active dataset and includes its supporting metric reference.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import List, Optional

from config import DEFAULT_CURRENCY_CODE
from sheetflow.analytics import AnalyticsResult
from sheetflow.utils import format_currency
from sheetflow.validation import DuplicateAnalysis


@dataclass(frozen=True)
class BusinessInsight:
    category: str    # "Revenue", "Concentration", "Trend", "Profitability", "Data Quality", "Inventory", "Payments"
    severity: str    # "positive", "info", "warning"
    headline: str
    evidence: str


def generate_insights(
    analytics: AnalyticsResult,
    dup_analysis: Optional[DuplicateAnalysis] = None,
    currency_code: str = DEFAULT_CURRENCY_CODE,
    missing_total_cells: int = 0,
    low_stock_threshold: int = 15,
) -> List[BusinessInsight]:
    """Generate factual, auditable insights strictly from computed metrics."""
    insights: List[BusinessInsight] = []
    kpis = analytics.kpis
    total_rev = kpis.get("total_revenue")

    # 1. Top-performing product share
    if not analytics.by_product.empty and total_rev and total_rev > 0:
        top_row = analytics.by_product.iloc[0]
        prod_name = str(top_row["Product"])
        prod_rev = float(top_row["Total Revenue"])
        share = float(top_row["Revenue Share %"])
        insights.append(
            BusinessInsight(
                category="Revenue",
                severity="positive",
                headline=f"{prod_name} is the highest-revenue product, accounting for {share:.1f}% of total sales.",
                evidence=f"{format_currency(prod_rev, currency_code)} out of {format_currency(total_rev, currency_code)} total revenue.",
            )
        )

    # 2. Customer concentration (top 5 named customers — matches Unique Customers KPI exactly!)
    if not analytics.by_customer.empty and total_rev and total_rev > 0:
        named_customers = analytics.by_customer[analytics.by_customer["Customer"] != "Unspecified"]
        unspec_rows = int(kpis.get("unspecified_customer_rows") or 0)
        unspec_df = analytics.by_customer[analytics.by_customer["Customer"] == "Unspecified"]
        total_named_count = int(kpis.get("unique_customers") or len(named_customers))

        n_top = min(5, len(named_customers))
        if len(named_customers) >= 3:
            top_n_rev = float(named_customers.head(n_top)["Total Revenue"].sum())
            top_share = top_n_rev / total_rev * 100.0
            severity = "warning" if top_share >= 60.0 and total_named_count >= 6 else "info"
            ev = f"Combined revenue: {format_currency(top_n_rev, currency_code)} across {total_named_count} named customer(s)."
            if not unspec_df.empty and unspec_rows > 0:
                unspec_rev = float(unspec_df["Total Revenue"].sum())
                ev += f" ({unspec_rows} row(s) with missing customer name = {format_currency(unspec_rev, currency_code)}.)"
            insights.append(
                BusinessInsight(
                    category="Concentration",
                    severity=severity,
                    headline=f"Top {n_top} customer(s) account for {top_share:.1f}% of revenue.",
                    evidence=ev,
                )
            )

    # 3. Period-over-period comparison (explicitly qualify partial periods!)
    pc = analytics.period_comparison
    if pc is not None and pc.change_pct is not None:
        if pc.is_partial_period:
            partial_suffix = " (partial period)"
            if pc.matched_change_pct is not None and pc.matched_days is not None:
                m_dir = "increased" if pc.matched_change_pct > 0 else ("decreased" if pc.matched_change_pct < 0 else "remained flat")
                headline = (
                    f"Like-for-like revenue (days 1–{pc.matched_days}) {m_dir} by {abs(pc.matched_change_pct):.1f}% "
                    f"in {pc.current_period_label} vs {pc.previous_period_label}{partial_suffix}."
                )
                sev = "positive" if pc.matched_change_pct > 0 else ("warning" if pc.matched_change_pct < -5 else "info")
                ev = (
                    f"{pc.comparison_note}. Unadjusted full-period totals: "
                    f"{format_currency(pc.previous_revenue, currency_code)} → {format_currency(pc.current_revenue, currency_code)} "
                    f"({pc.change_pct:+.1f}%)."
                )
            else:
                direction = "increased" if pc.change_pct > 0 else ("decreased" if pc.change_pct < 0 else "remained flat")
                headline = (
                    f"Revenue {direction} by {abs(pc.change_pct):.1f}% in {pc.current_period_label} "
                    f"vs {pc.previous_period_label}{partial_suffix}."
                )
                sev = "info"
                ev = (
                    f"{pc.comparison_note}. Totals: "
                    f"{format_currency(pc.previous_revenue, currency_code)} → {format_currency(pc.current_revenue, currency_code)}."
                )
            insights.append(BusinessInsight(category="Trend", severity=sev, headline=headline, evidence=ev))
        else:
            direction = "increased" if pc.change_pct > 0 else ("decreased" if pc.change_pct < 0 else "remained flat")
            sev = "positive" if pc.change_pct > 0 else ("warning" if pc.change_pct < -5 else "info")
            insights.append(
                BusinessInsight(
                    category="Trend",
                    severity=sev,
                    headline=(
                        f"Revenue {direction} by {abs(pc.change_pct):.1f}% in {pc.current_period_label} "
                        f"compared with {pc.previous_period_label}."
                    ),
                    evidence=(
                        f"{format_currency(pc.previous_revenue, currency_code)} → "
                        f"{format_currency(pc.current_revenue, currency_code)} "
                        f"({format_currency(pc.change_amount, currency_code)} change)."
                    ),
                )
            )

    # 4. Profitability summary
    gross_profit = kpis.get("gross_profit")
    gross_margin = kpis.get("gross_margin_pct")
    if gross_profit is not None and gross_margin is not None:
        sev = "positive" if gross_margin >= 25.0 else ("warning" if gross_margin < 10.0 else "info")
        insights.append(
            BusinessInsight(
                category="Profitability",
                severity=sev,
                headline=f"Gross profit margin stands at {gross_margin:.1f}% ({format_currency(gross_profit, currency_code)} gross profit).",
                evidence=f"Calculated from {analytics.cost_source}.",
            )
        )

    net_profit = kpis.get("net_profit")
    if net_profit is not None and kpis.get("total_expenses") is not None:
        sev = "positive" if net_profit > 0 else "warning"
        insights.append(
            BusinessInsight(
                category="Profitability",
                severity=sev,
                headline=f"Net profit after operating expenses is {format_currency(net_profit, currency_code)}.",
                evidence=(
                    f"Gross profit {format_currency(gross_profit, currency_code)} − "
                    f"Operating expenses {format_currency(kpis['total_expenses'], currency_code)}."
                ),
            )
        )

    # 5. Outstanding payments
    outstanding = kpis.get("outstanding_payments")
    unpaid_cnt = kpis.get("unpaid_order_count")
    if outstanding is not None and outstanding > 0:
        insights.append(
            BusinessInsight(
                category="Payments",
                severity="warning",
                headline=f"{format_currency(outstanding, currency_code)} in outstanding payments remains uncollected.",
                evidence=f"Affects {unpaid_cnt or 0} transaction(s) based on payment records.",
            )
        )

    # 6. Low-stock products
    low_stock_cnt = kpis.get("low_stock_count")
    if low_stock_cnt is not None and low_stock_cnt > 0:
        insights.append(
            BusinessInsight(
                category="Inventory",
                severity="warning",
                headline=f"{low_stock_cnt} product(s) are at or below the low-stock threshold ({low_stock_threshold} units).",
                evidence="Review the Low-Stock Products table for restocking priorities.",
            )
        )

    # 7. Data quality observations
    if analytics.work_missing_revenue_count > 0:
        insights.append(
            BusinessInsight(
                category="Data Quality",
                severity="warning",
                headline=f"{analytics.work_missing_revenue_count} record(s) have missing transaction amounts.",
                evidence="These rows are preserved as blank and excluded from revenue sums until reviewed.",
            )
        )

    if analytics.work_negative_revenue_count > 0:
        insights.append(
            BusinessInsight(
                category="Data Quality",
                severity="info",
                headline=f"{analytics.work_negative_revenue_count} record(s) contain negative revenue values (possible refunds/returns).",
                evidence="Included accurately in net totals; review in Data Cleaning if needed.",
            )
        )

    if dup_analysis is not None:
        if dup_analysis.exact_duplicate_extra_count > 0:
            insights.append(
                BusinessInsight(
                    category="Data Quality",
                    severity="warning",
                    headline=f"{dup_analysis.exact_duplicate_extra_count} exact duplicate row(s) require review.",
                    evidence="Detected across business columns only (source-file metadata ignored).",
                )
            )
        if dup_analysis.repeated_order_id_groups > 0:
            insights.append(
                BusinessInsight(
                    category="Data Quality",
                    severity="info",
                    headline=(
                        f"{dup_analysis.repeated_order_id_groups} order ID(s) span multiple line items "
                        f"({dup_analysis.repeated_order_id_count} rows)."
                    ),
                    evidence="Not flagged as duplicates because the line items differ.",
                )
            )

    if missing_total_cells > 0 and analytics.work_missing_revenue_count == 0:
        insights.append(
            BusinessInsight(
                category="Data Quality",
                severity="info",
                headline=f"{missing_total_cells:,} missing or blank cell(s) detected across the dataset.",
                evidence="Inspect per-column completeness under Data Quality.",
            )
        )

    return insights
