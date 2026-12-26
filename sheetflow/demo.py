"""Realistic fictional demo dataset generator for SheetFlow.

Company: Verdant Home & Supply Co. (fictional multi-branch home & office supply store).
All names, orders, emails, and amounts are completely fictional.
Includes deliberate, realistic spreadsheet imperfections:
- Leading-zero Order IDs (e.g., 001041)
- Multi-line orders (same Order ID, different products — NOT duplicates!)
- 3 exact duplicate line items across files
- Missing customer names and missing revenue values
- Inconsistent capitalization & extra whitespace
- Mixed date formats (YYYY-MM-DD vs DD-MM-YYYY)
- Slightly different column names across branches
- A refund (negative revenue/quantity)
- Pending/partial payments for Outstanding Payments
- Separate Operating Expenses and Inventory workbooks for Net Profit & Low-Stock KPIs
"""

from __future__ import annotations

import json
import random
from datetime import date, timedelta
from pathlib import Path
from typing import Dict, List, Tuple

import pandas as pd


DEMO_DIR = Path(__file__).resolve().parent.parent / "demo_data"

PRODUCTS = [
    # (Product, Category, Unit Selling Price INR, Unit Purchase Cost INR)
    ("Ergonomic Desk Chair", "Furniture", 6499.0, 4100.0),
    ("LED Architect Lamp", "Lighting", 1850.0, 980.0),
    ("Bamboo Monitor Stand", "Desk Accessories", 1499.0, 760.0),
    ("Ceramic Coffee Set", "Pantry", 1299.0, 680.0),
    ("Insulated Steel Flask", "Pantry", 799.0, 390.0),
    ("Linen Storage Basket", "Organization", 949.0, 470.0),
    ("Mechanical Keyboard", "Electronics", 3499.0, 2150.0),
    ("USB-C Docking Hub", "Electronics", 2799.0, 1680.0),
    ("Hardcover Dot Notebook", "Stationery", 449.0, 190.0),
    ("Recycled Kraft Mailers (50pk)", "Packaging", 699.0, 340.0),
]

CUSTOMERS = [
    "Aarav Studio",
    "Banyan Coworking",
    "Cedar Design Labs",
    "Deccan Roasters",
    "Indigo Interiors",
    "Kaveri Books",
    "Lotus Wellness",
    "Monsoon Media",
    "Narmada Logistics",
    "Orchid Hospitality",
    "Peacock Prints",
    "Saffron Bistro",
]

PAYMENT_METHODS = ["UPI", "Card", "Bank Transfer", "Cash"]


def _generate_branch_orders(
    rng: random.Random,
    start_order_num: int,
    order_count: int,
    start_date: date,
    end_date: date,
    branch_name: str,
    date_fmt: str = "%Y-%m-%d",
) -> List[dict]:
    rows: List[dict] = []
    span = max((end_date - start_date).days, 1)

    for i in range(order_count):
        order_id = f"{start_order_num + i:06d}"  # Intentional leading zeros
        o_date = start_date + timedelta(days=rng.randint(0, span))
        date_str = o_date.strftime(date_fmt)
        customer = rng.choice(CUSTOMERS)
        pay_method = rng.choice(PAYMENT_METHODS)

        # ~20% multi-line orders (same Order ID, distinct products)
        line_count = 2 if rng.random() < 0.22 else 1
        chosen_products = rng.sample(PRODUCTS, k=line_count)

        for prod, cat, unit_price, unit_cost in chosen_products:
            qty = rng.randint(1, 5)
            discount = float(rng.choice([0, 0, 0, 100, 200, 250]))
            gross = round(qty * unit_price, 2)
            revenue = round(max(gross - discount, 0.0), 2)

            roll = rng.random()
            if roll < 0.72:
                status = "Paid"
                amt_paid = revenue
            elif roll < 0.88:
                status = "Partial"
                amt_paid = round(revenue * 0.5, 2)
            else:
                status = "Pending"
                amt_paid = 0.0

            rows.append(
                {
                    "Order ID": order_id,
                    "Order Date": date_str,
                    "Customer Name": customer,
                    "Product": prod,
                    "Category": cat,
                    "Quantity": qty,
                    "Unit Selling Price": unit_price,
                    "Unit Purchase Cost": unit_cost,
                    "Discount": discount,
                    "Revenue": revenue,
                    "Payment Method": pay_method,
                    "Payment Status": status,
                    "Amount Paid": amt_paid,
                    "Branch": branch_name,
                }
            )
    rows.sort(key=lambda r: (r["Order ID"], r["Product"]))
    return rows


def generate_demo_datasets(output_dir: Path = DEMO_DIR) -> Tuple[List[Path], Dict[str, object]]:
    """Create demo spreadsheets and return (created_paths, expected_metrics_dict)."""
    output_dir.mkdir(parents=True, exist_ok=True)
    rng = random.Random(202612)

    # Branch 1: Mumbai (Oct 2026, clean base schema)
    mumbai_rows = _generate_branch_orders(
        rng, 1001, 28, date(2026, 10, 1), date(2026, 10, 31), "Mumbai Central", "%Y-%m-%d"
    )
    # Deliberate quality quirks
    mumbai_rows[3]["Customer Name"] = None
    mumbai_rows[8]["Product"] = f"  {mumbai_rows[8]['Product'].upper()}  "
    mumbai_rows[12]["Branch"] = "  mumbai central "
    # 1 exact duplicate inside Mumbai file
    mumbai_rows.append(dict(mumbai_rows[5]))

    # Branch 2: Bengaluru (Nov 2026, mixed DD-MM-YYYY date format + CSV + 1 missing Revenue + 1 refund)
    blr_rows = _generate_branch_orders(
        rng, 2001, 30, date(2026, 11, 1), date(2026, 11, 30), "Bengaluru Indiranagar", "%d-%m-%Y"
    )
    blr_rows[6]["Revenue"] = None
    blr_rows[11]["Customer Name"] = "   "
    # Legitimate refund row
    blr_rows.append(
        {
            "Order ID": "002999",
            "Order Date": "28-11-2026",
            "Customer Name": "Cedar Design Labs",
            "Product": "LED Architect Lamp",
            "Category": "Lighting",
            "Quantity": -1,
            "Unit Selling Price": 1850.0,
            "Unit Purchase Cost": 980.0,
            "Discount": 0.0,
            "Revenue": -1850.0,
            "Payment Method": "Card",
            "Payment Status": "Refunded",
            "Amount Paid": -1850.0,
            "Branch": "Bengaluru Indiranagar",
        }
    )
    # 1 exact duplicate inside Bengaluru
    blr_rows.append(dict(blr_rows[10]))

    # Branch 3: Delhi (Dec 2026, slightly different column headers!)
    delhi_rows = _generate_branch_orders(
        rng, 3001, 26, date(2026, 12, 1), date(2026, 12, 24), "Delhi Saket", "%Y-%m-%d"
    )
    delhi_rows[4]["Product"] = f" {delhi_rows[4]['Product'].lower()} "
    # 1 cross-file exact duplicate copied from Mumbai (tests metadata-independent dedup!)
    delhi_rows.append(dict(mumbai_rows[2]))

    mumbai_df = pd.DataFrame(mumbai_rows)
    blr_df = pd.DataFrame(blr_rows)
    delhi_df = pd.DataFrame(delhi_rows).rename(
        columns={
            "Customer Name": "Client",
            "Revenue": "Total Amount",
            "Order Date": "Invoice Date",
        }
    )

    # Expenses dataset (separate file for Net Profit!)
    expenses_rows = [
        {"Expense Date": "2026-10-05", "Category": "Store Rent", "Branch": "Mumbai Central", "Amount": 28000.0},
        {"Expense Date": "2026-10-18", "Category": "Utilities & Internet", "Branch": "Mumbai Central", "Amount": 4200.0},
        {"Expense Date": "2026-11-05", "Category": "Store Rent", "Branch": "Bengaluru Indiranagar", "Amount": 24000.0},
        {"Expense Date": "2026-11-15", "Category": "Marketing", "Branch": "All Branches", "Amount": 9500.0},
        {"Expense Date": "2026-12-05", "Category": "Store Rent", "Branch": "Delhi Saket", "Amount": 22000.0},
        {"Expense Date": "2026-12-19", "Category": "Logistics", "Branch": "All Branches", "Amount": 6800.0},
    ]
    expenses_df = pd.DataFrame(expenses_rows)

    # Inventory snapshot (separate file for Low-Stock Products!)
    inventory_rows = [
        {"SKU": "VH-001", "Product": "Ergonomic Desk Chair", "Category": "Furniture", "Stock on Hand": 8, "Reorder Level": 10},
        {"SKU": "VH-002", "Product": "LED Architect Lamp", "Category": "Lighting", "Stock on Hand": 24, "Reorder Level": 15},
        {"SKU": "VH-003", "Product": "Bamboo Monitor Stand", "Category": "Desk Accessories", "Stock on Hand": 11, "Reorder Level": 15},
        {"SKU": "VH-004", "Product": "Ceramic Coffee Set", "Category": "Pantry", "Stock on Hand": 32, "Reorder Level": 12},
        {"SKU": "VH-005", "Product": "Insulated Steel Flask", "Category": "Pantry", "Stock on Hand": 45, "Reorder Level": 20},
        {"SKU": "VH-006", "Product": "Linen Storage Basket", "Category": "Organization", "Stock on Hand": 14, "Reorder Level": 15},
        {"SKU": "VH-007", "Product": "Mechanical Keyboard", "Category": "Electronics", "Stock on Hand": 6, "Reorder Level": 10},
        {"SKU": "VH-008", "Product": "USB-C Docking Hub", "Category": "Electronics", "Stock on Hand": 19, "Reorder Level": 12},
        {"SKU": "VH-009", "Product": "Hardcover Dot Notebook", "Category": "Stationery", "Stock on Hand": 62, "Reorder Level": 25},
        {"SKU": "VH-010", "Product": "Recycled Kraft Mailers (50pk)", "Category": "Packaging", "Stock on Hand": 9, "Reorder Level": 20},
    ]
    inventory_df = pd.DataFrame(inventory_rows)

    p_mumbai = output_dir / "verdant_mumbai_oct_2026.xlsx"
    p_blr = output_dir / "verdant_bengaluru_nov_2026.csv"
    p_delhi = output_dir / "verdant_delhi_dec_2026.xlsx"
    p_exp = output_dir / "verdant_operating_expenses_q4.xlsx"
    p_inv = output_dir / "verdant_inventory_snapshot.xlsx"

    with pd.ExcelWriter(p_mumbai, engine="openpyxl") as writer:
        mumbai_df.to_excel(writer, sheet_name="Sales Oct", index=False)
        pd.DataFrame({"Note": ["Verdant Home & Supply Co. — Fictional demo data (Mumbai Central, Oct 2026)."]}).to_excel(
            writer, sheet_name="Readme", index=False
        )
    blr_df.to_csv(p_blr, index=False)
    with pd.ExcelWriter(p_delhi, engine="openpyxl") as writer:
        delhi_df.to_excel(writer, sheet_name="Sales Dec", index=False)
    with pd.ExcelWriter(p_exp, engine="openpyxl") as writer:
        expenses_df.to_excel(writer, sheet_name="Expenses", index=False)
    with pd.ExcelWriter(p_inv, engine="openpyxl") as writer:
        inventory_df.to_excel(writer, sheet_name="Inventory", index=False)

    # Calculate documented expected summary (raw, prior to dedup)
    aligned_delhi = delhi_df.rename(
        columns={"Client": "Customer Name", "Total Amount": "Revenue", "Invoice Date": "Order Date"}
    )
    combined = pd.concat([mumbai_df, blr_df, aligned_delhi], ignore_index=True)
    exact_dups = int(combined.duplicated(keep="first").sum())
    deduped = combined.drop_duplicates(keep="first")
    rev_num = pd.to_numeric(deduped["Revenue"], errors="coerce")
    cost_num = pd.to_numeric(deduped["Unit Purchase Cost"], errors="coerce") * pd.to_numeric(
        deduped["Quantity"], errors="coerce"
    )
    valid_pair = rev_num.notna() & cost_num.notna()
    total_rev_clean = round(float(rev_num.fillna(0).sum()), 2)
    total_cost_paired = round(float(cost_num.loc[valid_pair].sum()), 2)
    total_rev_paired = round(float(rev_num.loc[valid_pair].sum()), 2)
    total_expenses = round(float(expenses_df["Amount"].sum()), 2)
    low_stock_count = int((inventory_df["Stock on Hand"] <= 15).sum())

    expected = {
        "company": "Verdant Home & Supply Co. (Fictional)",
        "sales_files": [p_mumbai.name, p_blr.name, p_delhi.name],
        "expenses_file": p_exp.name,
        "inventory_file": p_inv.name,
        "raw_total_rows": int(len(combined)),
        "exact_duplicate_rows": exact_dups,
        "rows_after_dedup": int(len(deduped)),
        "unique_orders_after_dedup": int(deduped["Order ID"].nunique()),
        "revenue_after_dedup_inr": total_rev_clean,
        "gross_profit_after_dedup_inr": round(total_rev_paired - total_cost_paired, 2),
        "operating_expenses_inr": total_expenses,
        "net_profit_after_dedup_inr": round((total_rev_paired - total_cost_paired) - total_expenses, 2),
        "low_stock_products_lte_15": low_stock_count,
    }
    (output_dir / "expected_metrics.json").write_text(json.dumps(expected, indent=2), encoding="utf-8")

    return [p_mumbai, p_blr, p_delhi, p_exp, p_inv], expected


def load_demo_bytes(demo_dir: Path = DEMO_DIR) -> tuple[list[tuple[str, bytes]], bytes | None, bytes | None]:
    """Return (sales_files, expenses_bytes, inventory_bytes), generating if absent."""
    sales_names = [
        "verdant_mumbai_oct_2026.xlsx",
        "verdant_bengaluru_nov_2026.csv",
        "verdant_delhi_dec_2026.xlsx",
    ]
    exp_name = "verdant_operating_expenses_q4.xlsx"
    inv_name = "verdant_inventory_snapshot.xlsx"

    if not all((demo_dir / n).exists() for n in sales_names + [exp_name, inv_name]):
        generate_demo_datasets(demo_dir)

    sales_files = [(n, (demo_dir / n).read_bytes()) for n in sales_names]
    exp_bytes = (demo_dir / exp_name).read_bytes() if (demo_dir / exp_name).exists() else None
    inv_bytes = (demo_dir / inv_name).read_bytes() if (demo_dir / inv_name).exists() else None
    return sales_files, exp_bytes, inv_bytes


if __name__ == "__main__":
    paths, summary = generate_demo_datasets()
    print("Generated Verdant Home & Supply Co. demo datasets:")
    for p in paths:
        print("  -", p)
    print("Expected metrics:", json.dumps(summary, indent=2))
