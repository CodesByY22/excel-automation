"""Comprehensive automated QA test suite for SheetFlow."""

from __future__ import annotations

import io
import json
import unittest
from pathlib import Path

import openpyxl
import pandas as pd

from config import META_SOURCE_FILE, META_SOURCE_SHEET
from sheetflow.analytics import DashboardFilters, compute_analytics
from sheetflow.cleaning import (
    convert_column_type_step,
    filter_rows_step,
    handle_missing_values_step,
    normalize_case_step,
    remove_columns_step,
    remove_duplicates_step,
    rename_column_step,
    standardize_numeric_step,
    trim_whitespace_step,
)
from sheetflow.demo import DEMO_DIR, load_demo_bytes
from sheetflow.ingestion import CSVLoadOptions, get_excel_sheet_names, load_uploaded_file, merge_tables
from sheetflow.insights import generate_insights
from sheetflow.mapping import ColumnMapping, build_default_mapping, suggest_column_mappings
from sheetflow.reports import (
    ReportOptions,
    build_executive_report,
    build_simple_excel_dataset,
    validate_generated_workbook,
)
from sheetflow.utils import (
    format_currency,
    format_indian_number,
    sanitize_dataframe_for_csv,
    sanitize_formula_text,
    sha256_bytes,
)
from sheetflow.validation import (
    build_column_profile,
    detect_category_variants,
    identify_invalid_values,
    inspect_duplicates,
    inspect_missing_values,
    validate_tables,
)


ROOT_DIR = Path(__file__).resolve().parent.parent


class TestIngestionAndSafety(unittest.TestCase):
    def test_single_and_multi_sheet_excel(self) -> None:
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            pd.DataFrame({"Order ID": ["00101", "00102"], "Revenue": [100, 200]}).to_excel(
                writer, sheet_name="Jan", index=False
            )
            pd.DataFrame({"Order ID": ["00103"], "Revenue": [300]}).to_excel(
                writer, sheet_name="Feb", index=False
            )
        raw = buf.getvalue()
        sheets, err = get_excel_sheet_names(raw, "sales.xlsx")
        self.assertIsNone(err)
        self.assertEqual(sheets, ["Jan", "Feb"])

        t1 = load_uploaded_file(raw, "sales.xlsx", sheet_name="Jan")
        t2 = load_uploaded_file(raw, "sales.xlsx", sheet_name="Feb")
        self.assertTrue(t1.is_valid and t2.is_valid)
        self.assertEqual(t1.df["Order ID"].iloc[0], "00101")
        merged, _ = merge_tables([t1, t2], attach_source_metadata=True)
        self.assertEqual(len(merged), 3)
        self.assertIn(META_SOURCE_SHEET, merged.columns)

    def test_csv_encoding_delimiter_and_leading_zeros(self) -> None:
        raw = "Order ID;SKU;Customer;Amount\n00421;00099;Café Co;1500.50\n".encode("cp1252")
        tbl = load_uploaded_file(raw, "eu_export.csv")
        self.assertTrue(tbl.is_valid)
        self.assertEqual(tbl.delimiter_used, ";")
        self.assertEqual(tbl.encoding_used, "cp1252")
        self.assertEqual(tbl.df.iloc[0]["Order ID"], "00421")
        self.assertEqual(tbl.df.iloc[0]["SKU"], "00099")
        self.assertEqual(tbl.df.iloc[0]["Customer"], "Café Co")

        # Explicit override
        tbl2 = load_uploaded_file(
            raw, "eu_export.csv", csv_options=CSVLoadOptions(encoding="latin-1", delimiter=";")
        )
        self.assertTrue(tbl2.is_valid)

    def test_bad_files_and_duplicate_upload_hash(self) -> None:
        self.assertFalse(load_uploaded_file(b"", "empty.csv").is_valid)
        self.assertFalse(load_uploaded_file(b"corrupt", "bad.xlsx").is_valid)
        self.assertFalse(load_uploaded_file(b"legacy", "old.xls").is_valid)
        self.assertFalse(load_uploaded_file(b"abc", "notes.pdf").is_valid)

        data = b"A,B\n1,2\n"
        self.assertEqual(sha256_bytes(data), sha256_bytes(b"A,B\n1,2\n"))

    def test_formula_injection_sanitization(self) -> None:
        self.assertEqual(sanitize_formula_text("=CMD|' /C calc'!A0"), "'=CMD|' /C calc'!A0")
        self.assertEqual(sanitize_formula_text("+SUM(A1:A2)"), "'+SUM(A1:A2)")
        self.assertEqual(sanitize_formula_text("@evil"), "'@evil")
        self.assertEqual(sanitize_formula_text("-1+2"), "'-1+2")
        # Plain numeric strings and numeric types stay intact
        self.assertEqual(sanitize_formula_text("-1850.00"), "-1850.00")
        self.assertEqual(sanitize_formula_text(-1850.0), -1850.0)
        self.assertEqual(sanitize_formula_text("Normal Name"), "Normal Name")

        df = pd.DataFrame({"Name": ["=HYPERLINK('http://x')", "Alice"], "Total": [-200.0, 500.0]})
        safe = sanitize_dataframe_for_csv(df)
        self.assertTrue(safe["Name"].iloc[0].startswith("'="))
        self.assertEqual(safe["Total"].iloc[0], -200.0)

    def test_indian_currency_formatting(self) -> None:
        self.assertEqual(format_indian_number(1234567.89), "12,34,567.89")
        self.assertEqual(format_currency(1234567.5, "INR"), "₹12,34,567.50")
        self.assertEqual(format_currency(-500, "INR"), "-₹500.00")
        self.assertEqual(format_currency(1500.25, "USD"), "$1,500.25")
        self.assertEqual(format_currency(None, "INR"), "Unavailable")


class TestMappingValidationAndDuplicates(unittest.TestCase):
    def test_intelligent_mapping_and_ambiguity(self) -> None:
        cols = ["Invoice No", "Invoice Date", "Client", "Item Name", "Total Amount", "Unit Cost", "Qty"]
        suggestions = suggest_column_mappings(cols)
        self.assertEqual(suggestions["order_id"].column, "Invoice No")
        self.assertEqual(suggestions["customer"].column, "Client")
        self.assertEqual(suggestions["revenue"].column, "Total Amount")
        self.assertEqual(suggestions["unit_cost"].column, "Unit Cost")
        # Ensure Unit Cost is NOT mistakenly mapped as revenue
        mapping = build_default_mapping(cols)
        self.assertEqual(mapping.revenue, "Total Amount")

    def test_cross_file_exact_duplicates_vs_multiline_orders(self) -> None:
        t1 = load_uploaded_file(
            b"Order ID,Product,Qty,Revenue\n001,Chair,1,5000\n001,Lamp,2,3000\n002,Desk,1,8000\n",
            "branch_a.csv",
        )
        t2 = load_uploaded_file(
            b"Order ID,Product,Qty,Revenue\n002,Desk,1,8000\n003,Pen,5,250\n",
            "branch_b.csv",
        )
        merged, _ = merge_tables([t1, t2], attach_source_metadata=True)
        dup_info = inspect_duplicates(merged, order_id_col="Order ID")

        # 002 Desk appears in branch_a AND branch_b -> exact duplicate despite different source file!
        self.assertEqual(dup_info.exact_duplicate_extra_count, 1)
        # 001 Chair and 001 Lamp share Order ID -> multi-line order, NOT duplicate!
        self.assertEqual(dup_info.repeated_order_id_groups, 1)
        self.assertEqual(dup_info.repeated_order_id_count, 2)

    def test_invalid_values_and_refunds(self) -> None:
        df = pd.DataFrame(
            {
                "Order Date": ["2026-01-10", "not-a-date", "15-02-2026"],
                "Revenue": ["1000", "TBD", "-250"],
            }
        )
        issues = identify_invalid_values(df, date_columns=["Order Date"], numeric_columns=["Revenue"])
        issue_types = set(issues["Issue Type"].tolist())
        self.assertIn("Invalid Date", issue_types)
        self.assertIn("Non-Numeric Value", issue_types)
        self.assertIn("Negative Value / Refund", issue_types)


class TestCleaningAndUndoWorkflow(unittest.TestCase):
    def test_all_cleaning_operations_preserve_original(self) -> None:
        raw = pd.DataFrame(
            {
                "Order ID": ["001", "002", "002", "003"],
                "Customer": ["  alice  ", "bob", "bob", None],
                "Amount": [100.0, 200.0, 200.0, None],
                "Order Date": ["2026-01-05", "06-01-2026", "06-01-2026", "2026-01-08"],
                "Unused": ["x", "y", "y", "z"],
                META_SOURCE_FILE: ["a.csv", "a.csv", "b.csv", "b.csv"],
            }
        )
        snapshot = raw.copy()

        # Trim & case
        d1, s1 = trim_whitespace_step(raw)
        d2, s2 = normalize_case_step(d1, ["Customer"], mode="title")
        self.assertEqual(d2.iloc[0]["Customer"], "Alice")

        # Exact dedup ignoring source metadata
        d3, rem, s3 = remove_duplicates_step(d2)
        self.assertEqual(len(rem), 1)
        self.assertEqual(len(d3), 3)

        # Fill missing text
        d4, _ = handle_missing_values_step(d3, strategy="fill_text", columns=["Customer"], fill_value="Walk-in")
        self.assertEqual(d4.iloc[2]["Customer"], "Walk-in")

        # Rename, convert date, standardize numeric, remove column, filter
        d5, _ = rename_column_step(d4, "Amount", "Revenue")
        d6, _ = convert_column_type_step(d5, "Order Date", "date", date_format="%Y-%m-%d")
        self.assertEqual(d6.iloc[1]["Order Date"], "2026-01-06")

        d7, _ = standardize_numeric_step(d6, ["Revenue"], decimals=2)
        d8, _ = remove_columns_step(d7, ["Unused"])
        self.assertNotIn("Unused", d8.columns)
        self.assertIn(META_SOURCE_FILE, d8.columns)

        d9, _ = filter_rows_step(d8, "Revenue", "not_empty", action="keep")
        self.assertEqual(len(d9), 2)

        # Original must remain completely untouched
        pd.testing.assert_frame_equal(raw, snapshot)

        prof = build_column_profile(raw)
        self.assertGreaterEqual(len(prof), 4)


class TestAnalyticsInsightsAndReports(unittest.TestCase):
    def test_revenue_gross_and_net_profit_accuracy_with_filters(self) -> None:
        df = pd.DataFrame(
            {
                "Order ID": ["001", "001", "002", "003"],
                "Order Date": ["2026-10-05", "2026-10-05", "2026-11-12", "2026-11-18"],
                "Customer": ["Acme", "Acme", "Beta", "Beta"],
                "Product": ["Chair", "Lamp", "Chair", "Lamp"],
                "Category": ["Furniture", "Lighting", "Furniture", "Lighting"],
                "Quantity": [2, 1, 1, -1],
                "Unit Purchase Cost": [500.0, 200.0, 500.0, 200.0],
                "Revenue": [2000.0, 500.0, 1000.0, -500.0],  # Net rev = 3000, Cost = 1000+200+500-200 = 1500
                "Amount Paid": [2000.0, 500.0, 400.0, -500.0],  # Outstanding = 600
                "Branch": ["North", "North", "South", "South"],
            }
        )
        expenses = pd.DataFrame({"Expense": ["Rent"], "Amount": [400.0]})
        inventory = pd.DataFrame({"Product": ["Chair", "Lamp"], "Stock on Hand": [5, 40]})
        mapping = build_default_mapping(list(df.columns))

        res = compute_analytics(df, mapping, period_freq="Monthly", expenses_df=expenses, inventory_df=inventory, low_stock_threshold=10)
        self.assertAlmostEqual(res.kpis["total_revenue"], 3000.0, places=2)
        self.assertEqual(res.kpis["total_orders"], 3)
        self.assertAlmostEqual(res.kpis["gross_profit"], 1500.0, places=2)
        self.assertAlmostEqual(res.kpis["gross_margin_pct"], 50.0, places=2)
        self.assertAlmostEqual(res.kpis["net_profit"], 1100.0, places=2)
        self.assertAlmostEqual(res.kpis["outstanding_payments"], 600.0, places=2)
        self.assertEqual(res.kpis["low_stock_count"], 1)
        self.assertIsNotNone(res.period_comparison)

        # Filtered analytics
        flt = DashboardFilters(branches=["North"])
        res_f = compute_analytics(df, mapping, filters=flt)
        self.assertTrue(res_f.is_filtered)
        self.assertAlmostEqual(res_f.kpis["total_revenue"], 2500.0, places=2)
        self.assertEqual(res_f.kpis["total_orders"], 1)

        insights = generate_insights(res, inspect_duplicates(df, order_id_col="Order ID"), "INR")
        self.assertTrue(any("Gross profit margin" in i.headline for i in insights))
        self.assertTrue(any("outstanding" in i.headline.lower() for i in insights))

    def test_executive_excel_report_and_simple_export(self) -> None:
        sales_files, exp_bytes, inv_bytes = load_demo_bytes()
        expected = json.loads((DEMO_DIR / "expected_metrics.json").read_text(encoding="utf-8"))

        tables = []
        for name, b in sales_files:
            t = load_uploaded_file(b, name)
            t.df = t.df.rename(
                columns={"Client": "Customer Name", "Total Amount": "Revenue", "Invoice Date": "Order Date"}
            )
            tables.append(t)
        validations = validate_tables(tables, required_columns=[])
        merged, _ = merge_tables(tables, include_all_columns=True, normalize_headers=True, attach_source_metadata=True)
        self.assertEqual(len(merged), expected["raw_total_rows"])

        dup_before = inspect_duplicates(merged, order_id_col="Order ID")
        self.assertEqual(dup_before.exact_duplicate_extra_count, expected["exact_duplicate_rows"])

        cleaned, _, step = remove_duplicates_step(merged)
        self.assertEqual(len(cleaned), expected["rows_after_dedup"])

        exp_df = load_uploaded_file(exp_bytes, "expenses.xlsx").df
        inv_df = load_uploaded_file(inv_bytes, "inventory.xlsx").df
        mapping = build_default_mapping(merged.columns)
        analytics = compute_analytics(cleaned, mapping, expenses_df=exp_df, inventory_df=inv_df, low_stock_threshold=15)

        self.assertAlmostEqual(analytics.kpis["total_revenue"], expected["revenue_after_dedup_inr"], places=2)
        self.assertEqual(analytics.kpis["unique_customers"], 12)
        self.assertEqual(analytics.kpis["low_stock_count"], expected["low_stock_products_lte_15"])
        self.assertAlmostEqual(analytics.kpis["total_expenses"], expected["operating_expenses_inr"], places=2)

        miss_sum, _ = inspect_missing_values(cleaned)
        insights = generate_insights(analytics, inspect_duplicates(cleaned, order_id_col="Order ID"), "INR")
        opts = ReportOptions(
            report_title="Verdant Q4 Report",
            business_name="Verdant Home & Supply Co.",
            currency_code="INR",
            duplicates_removed_flag=True,
        )
        xlsx_bytes, sheets = build_executive_report(
            cleaned, len(merged), validations, miss_sum, dup_before, analytics, insights, [step], opts
        )
        ok, verified, err = validate_generated_workbook(xlsx_bytes)
        self.assertTrue(ok, err)
        self.assertIn("Executive Summary", verified)
        self.assertIn("Detailed Data", verified)
        self.assertIn("Sales Analysis", verified)
        self.assertIn("Product Performance", verified)
        self.assertIn("Cleaning History", verified)
        self.assertEqual(verified, sheets)

        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
        self.assertGreaterEqual(len(wb["Detailed Data"].tables), 1)
        self.assertGreaterEqual(len(wb["Sales Analysis"]._charts), 1)

        simple_bytes, simple_sheets = build_simple_excel_dataset(cleaned, currency_code="INR")
        self.assertEqual(simple_sheets, ["Dataset"])
        self.assertGreater(len(simple_bytes), 4000)

    def test_large_dataset_performance(self) -> None:
        # 10,000 rows processed in memory cleanly
        n = 10_000
        df = pd.DataFrame(
            {
                "Order ID": [f"{i:06d}" for i in range(n)],
                "Order Date": pd.date_range("2026-01-01", periods=n, freq="h").strftime("%Y-%m-%d"),
                "Product": [f"Item {i % 25}" for i in range(n)],
                "Category": [f"Cat {i % 5}" for i in range(n)],
                "Quantity": [1 + (i % 4) for i in range(n)],
                "Revenue": [100.0 + (i % 500) for i in range(n)],
            }
        )
        m = build_default_mapping(list(df.columns))
        res = compute_analytics(df, m)
        self.assertEqual(res.kpis["total_orders"], n)
        self.assertGreater(res.kpis["total_revenue"], 0)

    def test_user_weekday_sales_files(self) -> None:
        names = ["Monday_Sales.xlsx", "Tuesday_Sales.xlsx", "Wednesday_Sales.xlsx"]
        existing = [ROOT_DIR / n for n in names if (ROOT_DIR / n).exists()]
        if not existing:
            self.skipTest("Weekday sales sample files not present.")
        tables = [load_uploaded_file(p.read_bytes(), p.name) for p in existing]
        self.assertTrue(all(t.is_valid for t in tables))
        vals = validate_tables(tables)
        self.assertTrue(all(v.status == "Valid" for v in vals))
        merged, _ = merge_tables(tables, attach_source_metadata=True)
        m = build_default_mapping([c for c in merged.columns if not c.startswith("_sf_")])
        self.assertEqual(m.order_id, "Order_ID")
        self.assertEqual(m.revenue, "Sales")
        self.assertEqual(m.payment_method, "Payment_Method")

    def test_qa_regressions_filtered_net_profit_customers_variants_partial_period_and_report(self) -> None:
        sales_files, exp_bytes, inv_bytes = load_demo_bytes()
        tables = []
        for name, b in sales_files:
            t = load_uploaded_file(b, name)
            t.df = t.df.rename(
                columns={"Client": "Customer Name", "Total Amount": "Revenue", "Invoice Date": "Order Date"}
            )
            tables.append(t)
        validations = validate_tables(tables, required_columns=[])
        merged, _ = merge_tables(tables, include_all_columns=True, normalize_headers=True, attach_source_metadata=True)
        cleaned, _, step = remove_duplicates_step(merged)
        exp_df = load_uploaded_file(exp_bytes, "expenses.xlsx").df
        inv_df = load_uploaded_file(inv_bytes, "inventory.xlsx").df
        mapping = build_default_mapping(cleaned.columns)

        # 1. Full dataset: consistent customer count (12, NOT 13) + partial Dec period detected!
        full_analytics = compute_analytics(cleaned, mapping, period_freq="Monthly", expenses_df=exp_df, inventory_df=inv_df)
        self.assertEqual(full_analytics.kpis["unique_customers"], 12)
        full_insights = generate_insights(full_analytics, inspect_duplicates(cleaned, order_id_col="Order ID"), "INR")
        conc = [i for i in full_insights if i.category == "Concentration"][0]
        self.assertIn("12 named customer(s)", conc.evidence)
        self.assertNotIn("13 active", conc.evidence)
        self.assertIsNotNone(full_analytics.period_comparison)
        self.assertTrue(full_analytics.period_comparison.is_partial_period)
        self.assertEqual(full_analytics.period_comparison.matched_days, 23)
        trend_ins = [i for i in full_insights if i.category == "Trend"][0]
        self.assertIn("partial period", trend_ins.headline.lower())

        # 2. Dirty category / branch variants detected read-only
        snapshot = cleaned.copy()
        variants = detect_category_variants(cleaned, ["Product", "Branch"])
        pd.testing.assert_frame_equal(cleaned, snapshot)
        self.assertFalse(variants.empty)
        self.assertIn("Branch", set(variants["Column"]))
        self.assertIn("Product", set(variants["Column"]))

        # 3. Filtered to Ergonomic Desk Chair: Net Profit MUST be None/Unavailable (never -23,280!)
        flt = DashboardFilters(products=["Ergonomic Desk Chair"])
        flt_analytics = compute_analytics(cleaned, mapping, filters=flt, expenses_df=exp_df, inventory_df=inv_df)
        self.assertAlmostEqual(flt_analytics.kpis["gross_profit"], 71220.0, places=2)
        self.assertIsNone(flt_analytics.kpis["net_profit"])
        self.assertIn("Net Profit", flt_analytics.unavailable_metrics)
        self.assertEqual(flt_analytics.kpis["expenses_scope"], "workspace_wide")
        self.assertEqual(flt_analytics.kpis["inventory_scope"], "workspace_wide")

        # 4. Filtered Excel report records active filters, session-based wording & omits Net Profit
        flt_df = cleaned[cleaned["Product"] == "Ergonomic Desk Chair"].copy()
        miss_sum, _ = inspect_missing_values(flt_df)
        dup_flt = inspect_duplicates(flt_df, order_id_col="Order ID")
        opts = ReportOptions(
            report_title="Filtered Test Report",
            currency_code="INR",
            is_filtered_export=True,
            filter_summary=flt.summary_labels(),
            duplicates_removed_flag=True,
        )
        xlsx_bytes, _ = build_executive_report(
            flt_df, len(merged), validations, miss_sum, dup_flt, flt_analytics, [], [step], opts
        )
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
        exec_text = "\n".join(
            str(cell.value)
            for row in wb["Executive Summary"].iter_rows()
            for cell in row
            if cell.value is not None
        )
        self.assertIn("Product: Ergonomic Desk Chair", exec_text)
        self.assertIn("session-based processing", exec_text.lower())
        self.assertNotIn("local processing", exec_text.lower())
        self.assertNotIn("-23280", exec_text)
        self.assertIn("Unavailable on filtered views", exec_text)
        self.assertIn("workspace-wide", exec_text.lower())

    def test_gross_profit_consistency_linen_storage_basket_and_hidden_dev_text(self) -> None:
        sales_files, exp_bytes, inv_bytes = load_demo_bytes()
        tables = []
        for name, b in sales_files:
            t = load_uploaded_file(b, name)
            t.df = t.df.rename(
                columns={"Client": "Customer Name", "Total Amount": "Revenue", "Invoice Date": "Order Date"}
            )
            tables.append(t)
        validations = validate_tables(tables, required_columns=[])
        merged, _ = merge_tables(tables, include_all_columns=True, normalize_headers=True, attach_source_metadata=True)
        cleaned, _, step = remove_duplicates_step(merged)
        exp_df = load_uploaded_file(exp_bytes, "expenses.xlsx").df
        inv_df = load_uploaded_file(inv_bytes, "inventory.xlsx").df
        mapping = build_default_mapping(cleaned.columns)

        flt = DashboardFilters(products=["Linen Storage Basket"])
        res = compute_analytics(cleaned, mapping, filters=flt, expenses_df=exp_df, inventory_df=inv_df)

        # Single consistent policy: ALL views exclude Order 002006 (missing revenue, Rs 1,410 cost)
        expected_gp = 17102.0
        self.assertAlmostEqual(res.kpis["gross_profit"], expected_gp, places=2)
        self.assertAlmostEqual(float(res.by_product["Gross Profit"].sum()), expected_gp, places=2)
        self.assertAlmostEqual(float(res.by_category["Gross Profit"].sum()), expected_gp, places=2)
        self.assertAlmostEqual(float(res.by_branch_or_source["Gross Profit"].sum()), expected_gp, places=2)
        self.assertAlmostEqual(float(res.by_period["Gross Profit"].sum()), expected_gp, places=2)
        self.assertEqual(res.kpis["incomplete_profit_rows"], 1)
        self.assertTrue(any("Incomplete profit records" in w for w in res.warnings))

        # Verify Excel Executive Summary AND Product Performance sheet agree identically
        flt_df = cleaned[cleaned["Product"] == "Linen Storage Basket"].copy()
        miss_sum, _ = inspect_missing_values(flt_df)
        dup_flt = inspect_duplicates(flt_df, order_id_col="Order ID")
        opts = ReportOptions(
            report_title="Linen Storage Basket Check",
            currency_code="INR",
            is_filtered_export=True,
            filter_summary=flt.summary_labels(),
            duplicates_removed_flag=True,
        )
        xlsx_bytes, _ = build_executive_report(
            flt_df, len(merged), validations, miss_sum, dup_flt, res, [], [step], opts
        )
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
        ws_prod = wb["Product Performance"]
        headers = [ws_prod.cell(row=4, column=c).value for c in range(1, ws_prod.max_column + 1)]
        gp_col = headers.index("Gross Profit") + 1
        self.assertAlmostEqual(float(ws_prod.cell(row=5, column=gp_col).value), expected_gp, places=2)

        exec_text = "\n".join(
            str(cell.value)
            for row in wb["Executive Summary"].iter_rows()
            for cell in row
            if cell.value is not None
        )
        self.assertIn("Gross Profit Policy", exec_text)
        self.assertIn("1 incomplete row(s) excluded", exec_text)

        # Verify no developer config instructions leak into components.py
        comp_src = (ROOT_DIR / "sheetflow" / "ui" / "components.py").read_text(encoding="utf-8")
        self.assertNotIn("SHEETFLOW_CONTACT_URL", comp_src)
        self.assertNotIn("config.py", comp_src)


if __name__ == "__main__":
    unittest.main()
