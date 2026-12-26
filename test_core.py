"""Automated test suite for the Excel Automation Tool core modules."""

from __future__ import annotations

import io
import unittest
from pathlib import Path

import openpyxl
import pandas as pd

from processor import (
    CleaningOptions,
    SalesColumnMapping,
    apply_cleaning_operations,
    compute_sales_summary,
    detect_sales_columns,
    get_excel_sheet_names,
    inspect_duplicates,
    inspect_missing_values,
    load_uploaded_file,
    merge_tables,
    prepare_df_for_display,
    validate_tables,
)
from report_builder import build_excel_report


SAMPLE_DIR = Path(__file__).parent / "sample_data"


def _df_to_xlsx_bytes(df: pd.DataFrame, sheet_name: str = "Sheet1") -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
    return buf.getvalue()


class TestFileLoading(unittest.TestCase):
    def test_load_csv_utf8_and_cp1252_fallback(self) -> None:
        utf8_bytes = "Order ID,Product,Total\n1,Widget,10.50\n".encode("utf-8")
        table = load_uploaded_file(utf8_bytes, "sales.csv")
        self.assertTrue(table.is_valid)
        self.assertEqual(table.row_count, 1)
        self.assertEqual(table.col_count, 3)

        cp1252_bytes = "Order ID,Product,Total\n1,Café Mug,12.00\n".encode("cp1252")
        table_cp = load_uploaded_file(cp1252_bytes, "legacy.csv")
        self.assertTrue(table_cp.is_valid)
        self.assertEqual(table_cp.encoding_used, "cp1252")
        self.assertTrue(any("fallback" in w.lower() and "encoding" in w.lower() for w in table_cp.warnings))
        self.assertEqual(table_cp.df.iloc[0]["Product"], "Café Mug")

    def test_load_excel_multisheet_and_sheet_names(self) -> None:
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            pd.DataFrame({"A": [1, 2]}).to_excel(writer, sheet_name="First", index=False)
            pd.DataFrame({"B": [3, 4, 5]}).to_excel(writer, sheet_name="Second", index=False)
        raw = buf.getvalue()

        sheets, err = get_excel_sheet_names(raw, "multi.xlsx")
        self.assertIsNone(err)
        self.assertEqual(sheets, ["First", "Second"])

        tbl = load_uploaded_file(raw, "multi.xlsx", sheet_name="Second")
        self.assertTrue(tbl.is_valid)
        self.assertEqual(tbl.sheet_name, "Second")
        self.assertEqual(tbl.row_count, 3)
        self.assertEqual(list(tbl.df.columns), ["B"])

    def test_error_handling_for_bad_files(self) -> None:
        empty_tbl = load_uploaded_file(b"", "empty.csv")
        self.assertFalse(empty_tbl.is_valid)

        empty_csv = load_uploaded_file(b"   \n  ", "blank.csv")
        self.assertFalse(empty_csv.is_valid)

        xls_tbl = load_uploaded_file(b"dummy", "old_file.xls")
        self.assertFalse(xls_tbl.is_valid)
        self.assertIn(".xlsx", xls_tbl.error or "")

        unsupported = load_uploaded_file(b"hello", "notes.txt")
        self.assertFalse(unsupported.is_valid)

        corrupt_xlsx = load_uploaded_file(b"not a valid zip file", "broken.xlsx")
        self.assertFalse(corrupt_xlsx.is_valid)

    def test_duplicate_headers_renamed_safely(self) -> None:
        csv_bytes = b"Item,Item,Price\nApple,Red,1.50\n"
        tbl = load_uploaded_file(csv_bytes, "duphdr.csv")
        self.assertTrue(tbl.is_valid)
        self.assertEqual(list(tbl.df.columns), ["Item", "Item_dup1", "Price"])
        self.assertTrue(any("Duplicate column header" in w for w in tbl.warnings))

    def test_formatted_excel_sheet_header_detection_and_empty_margins(self) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Report"
        ws["B2"] = "Excel Sample Data"
        ws["B4"] = "Sales Table"
        # Row 6 has real headers with empty leading col A and empty trailing col E
        ws.cell(row=6, column=2, value="ID")
        ws.cell(row=6, column=3, value="Name")
        ws.cell(row=6, column=4, value="Amount")
        ws.cell(row=7, column=2, value="X-1")
        ws.cell(row=7, column=3, value="Widget")
        ws.cell(row=7, column=4, value=42.5)
        ws.cell(row=7, column=5, value=None)  # Force trailing blank col E

        buf = io.BytesIO()
        wb.save(buf)
        tbl = load_uploaded_file(buf.getvalue(), "formatted.xlsx")
        self.assertTrue(tbl.is_valid)
        self.assertEqual(list(tbl.df.columns), ["ID", "Name", "Amount"])
        self.assertEqual(tbl.row_count, 1)
        self.assertEqual(tbl.df.iloc[0]["Name"], "Widget")
        self.assertTrue(any("detected header at row 6" in w for w in tbl.info_notes))


class TestValidationAndMerging(unittest.TestCase):
    def setUp(self) -> None:
        self.t1 = load_uploaded_file(
            b"Order ID,Order Date,Product,Total Amount\n1,2026-01-01,Pen,5.00\n",
            "part1.csv",
        )
        self.t2 = load_uploaded_file(
            b"Order ID, Order Date ,Product,Total Amount,Rep\n2,2026-02-01,Book,15.00,Alex\n",
            "part2.csv",
        )
        self.t3 = load_uploaded_file(
            b"Order ID,Order Date\n3,2026-03-01\n",
            "missing.csv",
        )

    def test_validation_strict_vs_relaxed(self) -> None:
        strict_res = validate_tables([self.t1, self.t2, self.t3], match_case_and_whitespace=True)
        self.assertEqual(strict_res[0].status, "Valid")
        self.assertEqual(strict_res[1].status, "Error")  # ' Order Date ' vs 'Order Date'
        self.assertEqual(strict_res[2].status, "Error")  # missing Product, Total Amount

        relaxed_res = validate_tables([self.t1, self.t2, self.t3], match_case_and_whitespace=False)
        self.assertEqual(relaxed_res[1].status, "Warning")  # extra col + spacing diff
        self.assertIn("Rep", relaxed_res[1].extra_columns)
        self.assertEqual(relaxed_res[2].status, "Error")

    def test_merge_preserves_originals_and_supports_options(self) -> None:
        orig_cols_t2 = list(self.t2.df.columns)
        merged_all, _ = merge_tables(
            [self.t1, self.t2],
            include_all_columns=True,
            add_source_column=True,
            normalize_headers=True,
        )
        # Original table must remain untouched
        self.assertEqual(list(self.t2.df.columns), orig_cols_t2)
        self.assertEqual(len(merged_all), 2)
        self.assertIn("Rep", merged_all.columns)
        self.assertIn("Order Date", merged_all.columns)
        self.assertNotIn(" Order Date ", merged_all.columns)
        self.assertIn("Source File", merged_all.columns)

        merged_strict, notes = merge_tables(
            [self.t1, self.t2],
            include_all_columns=False,
            add_source_column=False,
            normalize_headers=True,
        )
        self.assertNotIn("Rep", merged_strict.columns)
        self.assertTrue(any("Excluded non-shared" in n for n in notes))


class TestInspectionAndCleaning(unittest.TestCase):
    def setUp(self) -> None:
        self.df = pd.DataFrame(
            {
                "Order ID": ["A1", "A2", "A2", "A3"],
                "Customer": ["Alice", "Bob", "Bob", "   "],
                "Product": ["  Mug  ", "Hat", "Hat", None],
                "Amount": [10.0, 20.0, 20.0, None],
            }
        )

    def test_missing_value_inspection_is_read_only(self) -> None:
        snapshot = self.df.copy()
        summary, rows_missing = inspect_missing_values(self.df)
        pd.testing.assert_frame_equal(self.df, snapshot)

        lookup = dict(zip(summary["Column"], summary["Missing Count"]))
        self.assertEqual(lookup["Customer"], 1)  # whitespace-only treated as missing
        self.assertEqual(lookup["Product"], 1)
        self.assertEqual(lookup["Amount"], 1)
        self.assertEqual(len(rows_missing), 1)

    def test_duplicate_inspection_and_default_preservation(self) -> None:
        dup_rows, extra_count = inspect_duplicates(self.df)
        self.assertEqual(extra_count, 1)
        self.assertEqual(len(dup_rows), 2)

        cleaned, removed, log = apply_cleaning_operations(self.df, CleaningOptions())
        self.assertEqual(len(cleaned), len(self.df))
        self.assertTrue(removed.empty)
        self.assertIn("original data preserved", log[0].lower())

    def test_explicit_cleaning_operations(self) -> None:
        original_copy = self.df.copy()
        opts = CleaningOptions(
            trim_whitespace=True,
            remove_duplicates=True,
            duplicate_subset=["Order ID"],
            duplicate_keep="first",
            missing_strategy="fill_text",
            fill_text_value="Unknown",
        )
        cleaned, removed, log = apply_cleaning_operations(self.df, opts)
        # Source df must be unchanged
        pd.testing.assert_frame_equal(self.df, original_copy)
        self.assertEqual(len(removed), 1)
        self.assertEqual(len(cleaned), 3)
        self.assertEqual(cleaned.iloc[0]["Product"], "Mug")
        self.assertEqual(cleaned.iloc[2]["Customer"], "Unknown")
        self.assertEqual(cleaned.iloc[2]["Product"], "Unknown")
        self.assertTrue(len(log) >= 3)

        # Numeric fill with 0
        filled_num, _, _ = apply_cleaning_operations(
            self.df,
            CleaningOptions(missing_strategy="fill_zero_numeric", missing_columns=["Amount"]),
        )
        self.assertEqual(filled_num.iloc[3]["Amount"], 0.0)

        # Drop rows with missing values
        dropped, _, _ = apply_cleaning_operations(
            self.df,
            CleaningOptions(missing_strategy="drop_rows", missing_columns=["Amount"]),
        )
        self.assertEqual(len(dropped), 3)


class TestSalesSummaryAndReport(unittest.TestCase):
    def test_detect_and_compute_sales_summary_calculated_revenue(self) -> None:
        df = pd.DataFrame(
            {
                "Order Date": ["2026-01-15", "2026-02-10", "bad-date"],
                "Order ID": ["O1", "O2", "O3"],
                "Product": ["Lamp", "Desk", "Lamp"],
                "Category": ["Home", "Office", "Home"],
                "Region": ["East", "West", "East"],
                "Customer": ["Acme", "Beta", "Acme"],
                "Qty": [2, 1, 3],
                "Unit Price": ["$25.00", "$100.00", "$25.00"],
            }
        )
        mapping = detect_sales_columns(list(df.columns))
        self.assertEqual(mapping.date, "Order Date")
        self.assertEqual(mapping.quantity, "Qty")
        self.assertIsNone(mapping.revenue)

        summary = compute_sales_summary(df, mapping, period_freq="Monthly")
        self.assertIn("Calculated", summary.revenue_source)
        self.assertAlmostEqual(summary.kpis["total_revenue"], 225.0, places=2)
        self.assertEqual(summary.kpis["total_orders"], 3)
        self.assertAlmostEqual(summary.kpis["total_units"], 6.0, places=2)
        self.assertEqual(len(summary.by_period), 2)
        self.assertTrue(any("invalid date" in w.lower() for w in summary.warnings))

    def test_excel_report_structure_formulas_and_charts(self) -> None:
        df = pd.DataFrame(
            {
                "Order ID": ["100", "101", "101"],
                "Order Date": ["2026-01-05", "2026-02-12", "2026-02-12"],
                "Product": ["Scanner", "Printer", "Printer"],
                "Category": ["Tech", "Tech", "Tech"],
                "Region": ["North", "South", "South"],
                "Customer": ["Cafe A", "Shop B", "Shop B"],
                "Quantity": [2, 1, 1],
                "Total Amount": [100.0, 200.0, 200.0],
            }
        )
        tbl = load_uploaded_file(_df_to_xlsx_bytes(df, "Sales"), "sales.xlsx", sheet_name="Sales")
        vals = validate_tables([tbl])
        missing_summary, _ = inspect_missing_values(df)
        dup_rows, _ = inspect_duplicates(df)
        mapping = detect_sales_columns(list(df.columns))
        summary = compute_sales_summary(df, mapping)

        report_bytes = build_excel_report(
            merged_df=df,
            raw_row_count=len(df),
            validation_results=vals,
            missing_summary_df=missing_summary,
            duplicates_df=dup_rows,
            sales_summary=summary,
            audit_log=["No cleaning operations applied — original data preserved."],
            report_title="Unit Test Report",
            currency_symbol="$",
        )
        self.assertGreater(len(report_bytes), 5000)

        wb = openpyxl.load_workbook(io.BytesIO(report_bytes))
        for expected in (
            "Executive Summary",
            "Detailed Data",
            "Sales Analysis",
            "Product Performance",
            "Customer Analysis",
            "Sales Trends",
            "Data Quality",
            "Duplicate Review",
            "Validation Log",
        ):
            self.assertIn(expected, wb.sheetnames)

        # Verify Detailed Data preserves exact row count + header
        ws_data = wb["Detailed Data"]
        self.assertEqual(ws_data.max_row, 4)
        self.assertGreaterEqual(len(ws_data.tables), 1)

        # Verify Sales Analysis includes live Excel SUM formulas and charts
        ws_sales = wb["Sales Analysis"]
        formulas = [
            cell.value
            for row in ws_sales.iter_rows()
            for cell in row
            if isinstance(cell.value, str) and cell.value.startswith("=SUM(")
        ]
        self.assertTrue(len(formulas) >= 2)
        self.assertTrue(len(ws_sales._charts) >= 1)

    def test_sample_datasets_pipeline(self) -> None:
        files = [
            "q1_sales.xlsx",
            "q2_sales.csv",
            "q3_sales_extra_col.xlsx",
            "invalid_missing_cols.csv",
        ]
        tables = [load_uploaded_file((SAMPLE_DIR / f).read_bytes(), f) for f in files]
        self.assertTrue(all(t.is_valid for t in tables))

        val = validate_tables(tables, match_case_and_whitespace=False)
        self.assertEqual(val[0].status, "Valid")
        self.assertEqual(val[1].status, "Valid")
        self.assertEqual(val[2].status, "Warning")
        self.assertEqual(val[3].status, "Error")

        valid_only = [t for t, v in zip(tables, val) if v.can_merge]
        merged, _ = merge_tables(valid_only, include_all_columns=True, normalize_headers=True)
        self.assertEqual(len(merged), 47 + 43 + 38)  # Includes intentional dupes preserved by default

        _, extra_dups = inspect_duplicates(merged)
        self.assertEqual(extra_dups, 3)

        display_safe = prepare_df_for_display(merged)
        self.assertEqual(len(display_safe), len(merged))


if __name__ == "__main__":
    unittest.main()
