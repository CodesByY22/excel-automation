"""Generate realistic small-business sample CSV and Excel datasets."""

from __future__ import annotations

import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd


SAMPLE_DIR = Path(__file__).parent / "sample_data"

CATALOG = [
    ("Wireless Barcode Scanner", "Electronics", 64.99),
    ("Thermal Receipt Printer", "Electronics", 149.00),
    ("POS Tablet Stand", "Hardware", 42.50),
    ("Kraft Shipping Boxes (25pk)", "Packaging", 28.00),
    ("Eco Bubble Mailers (50pk)", "Packaging", 22.75),
    ("Stainless Counter Mat", "Store Supplies", 19.50),
    ("Artisan Coffee Beans (1kg)", "Breakroom", 26.00),
    ("Ceramic Display Tray", "Merchandising", 34.00),
    ("LED Shelf Strip Kit", "Lighting", 54.00),
    ("Label Sticker Rolls (10pk)", "Packaging", 16.50),
]

CUSTOMERS = [
    "Oakridge Cafe",
    "Harborview Books",
    "Maple Street Bakery",
    "Greenleaf Market",
    "Coastal Roasters",
    "Summit Fitness",
    "Pinecone Boutique",
    "Bluebell Florist",
    "Riverbend Hardware",
    "Sunset Provisions",
]

REGIONS = ["North", "South", "East", "West"]
REPS = ["Maya Lin", "Devon Brooks", "Sofia Alvarez", "Noah Patel"]


def _make_orders(
    rng: random.Random,
    start_id: int,
    count: int,
    start_date: date,
    end_date: date,
    include_rep: bool = False,
) -> list[dict]:
    span_days = (end_date - start_date).days
    rows: list[dict] = []
    for i in range(count):
        product, category, unit_price = rng.choice(CATALOG)
        qty = rng.randint(1, 8)
        order_date = start_date + timedelta(days=rng.randint(0, span_days))
        row = {
            "Order ID": f"HG-{start_id + i:04d}",
            "Order Date": order_date.strftime("%Y-%m-%d"),
            "Product": product,
            "Category": category,
            "Customer": rng.choice(CUSTOMERS),
            "Region": rng.choice(REGIONS),
            "Quantity": qty,
            "Unit Price": round(unit_price, 2),
            "Total Amount": round(qty * unit_price, 2),
        }
        if include_rep:
            row["Sales Rep"] = rng.choice(REPS)
        rows.append(row)
    rows.sort(key=lambda r: (r["Order Date"], r["Order ID"]))
    return rows


def generate_all(output_dir: Path = SAMPLE_DIR) -> list[Path]:
    """Create sample CSV and XLSX files in output_dir and return their paths."""
    output_dir.mkdir(parents=True, exist_ok=True)
    rng = random.Random(2026)

    # 1. Q1 Sales (.xlsx with 2 sheets, 2 intentional duplicate rows, 2 missing cells, 1 padded string)
    q1_rows = _make_orders(rng, 1001, 45, date(2026, 1, 2), date(2026, 3, 30))
    q1_rows[4]["Customer"] = None
    q1_rows[18]["Region"] = ""
    q1_rows[10]["Product"] = f"  {q1_rows[10]['Product']}  "
    q1_rows.append(dict(q1_rows[7]))
    q1_rows.append(dict(q1_rows[22]))
    q1_df = pd.DataFrame(q1_rows)
    notes_df = pd.DataFrame(
        {
            "Note": [
                "Harbor Goods Supply Co. — Q1 2026 Sales Export",
                "Includes two duplicate export rows and two blank fields for quality checks.",
                "Use the 'Q1 Sales' sheet when importing.",
            ]
        }
    )
    q1_path = output_dir / "q1_sales.xlsx"
    with pd.ExcelWriter(q1_path, engine="openpyxl") as writer:
        q1_df.to_excel(writer, sheet_name="Q1 Sales", index=False)
        notes_df.to_excel(writer, sheet_name="Notes", index=False)

    # 2. Q2 Sales (.csv, matching schema, 1 missing Total Amount, 1 duplicate row)
    q2_rows = _make_orders(rng, 2001, 42, date(2026, 4, 1), date(2026, 6, 29))
    q2_rows[14]["Total Amount"] = None
    q2_rows[29]["Customer"] = None
    q2_rows.append(dict(q2_rows[12]))
    q2_path = output_dir / "q2_sales.csv"
    pd.DataFrame(q2_rows).to_csv(q2_path, index=False)

    # 3. Q3 Sales (.xlsx with extra column 'Sales Rep' and subtle header casing/space difference)
    q3_rows = _make_orders(rng, 3001, 38, date(2026, 7, 1), date(2026, 9, 29), include_rep=True)
    q3_rows[6]["Region"] = None
    q3_df = pd.DataFrame(q3_rows).rename(
        columns={"Order Date": " Order Date ", "Region": "region"}
    )
    q3_path = output_dir / "q3_sales_extra_col.xlsx"
    q3_df.to_excel(q3_path, sheet_name="Q3 Sales", index=False)

    # 4. Invalid schema CSV (missing required columns for testing validation & error handling)
    invalid_df = pd.DataFrame(
        [
            {"Order ID": "BAD-01", "Order Date": "2026-10-02", "Customer": "Oakridge Cafe", "Quantity": 3},
            {"Order ID": "BAD-02", "Order Date": "2026-10-05", "Customer": "Summit Fitness", "Quantity": 1},
            {"Order ID": "BAD-03", "Order Date": "2026-10-09", "Customer": "Harborview Books", "Quantity": 5},
        ]
    )
    invalid_path = output_dir / "invalid_missing_cols.csv"
    invalid_df.to_csv(invalid_path, index=False)

    return [q1_path, q2_path, q3_path, invalid_path]


if __name__ == "__main__":
    created = generate_all()
    print("Generated sample datasets:")
    for path in created:
        print(f"  - {path}")
