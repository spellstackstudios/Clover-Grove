#!/usr/bin/env python3
"""
Clover Grove - Bulk UPC Generator
Generates UPC-A codes for inventory items and exports a file matching the official
Clover Inventory Import/Export template (v2.0.0) exactly.

Usage:
    python upc_generator.py input.csv --output clover_import.xlsx
    python upc_generator.py input.xlsx --prefix 2 --start 100000

The output workbook is a copy of the blank template with the Items sheet populated.
Product Code column is filled with generated UPCs. All other sheets remain unchanged.
"""

import argparse
import random
import sys
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


# Exact column order from Blank Template.xlsx Items sheet (25 columns)
ITEMS_COLUMNS = [
    "Clover ID",
    "Name",
    "Alternate Name",
    "Description",
    "Price",
    "Price Type",
    "Price Unit",
    "Cost",
    "Product Code",
    "SKU",
    "Quantity",
    "Hidden?",
    "Default tax rates?",
    "Non-revenue item?",
    "Cash discount?",
    "Printer Labels",
    "Modifier Groups",
    "Categories",
    "Tax Rates",
    "Variant Attribute",
    "Variant Option",
    "Variant Attribute",
    "Variant Option",
    "Variant Attribute",
    "Variant Option",
]

# Mapping from common input column names to template columns (case-insensitive)
COLUMN_MAP = {
    "name": "Name",
    "item name": "Name",
    "item": "Name",
    "alternate name": "Alternate Name",
    "alt name": "Alternate Name",
    "description": "Description",
    "desc": "Description",
    "price": "Price",
    "price type": "Price Type",
    "price unit": "Price Unit",
    "cost": "Cost",
    "wholesale cost": "Cost",
    "sku": "SKU",
    "quantity": "Quantity",
    "qty": "Quantity",
    "stock quantity": "Quantity",
    "hidden": "Hidden?",
    "hidden?": "Hidden?",
    "default tax rates": "Default tax rates?",
    "default tax rates?": "Default tax rates?",
    "non-revenue item": "Non-revenue item?",
    "non-revenue item?": "Non-revenue item?",
    "cash discount": "Cash discount?",
    "cash discount?": "Cash discount?",
    "printer labels": "Printer Labels",
    "modifier groups": "Modifier Groups",
    "categories": "Categories",
    "category": "Categories",
    "tax rates": "Tax Rates",
    "variant attribute": "Variant Attribute",
    "variant option": "Variant Option",
}


def calculate_upc_check_digit(code11: str) -> str:
    """Calculate UPC-A check digit for the first 11 digits."""
    if len(code11) != 11 or not code11.isdigit():
        raise ValueError("First 11 digits must be numeric")
    odd_sum = sum(int(code11[i]) for i in range(0, 11, 2))
    even_sum = sum(int(code11[i]) for i in range(1, 11, 2))
    total = odd_sum * 3 + even_sum
    check = (10 - (total % 10)) % 10
    return str(check)


def generate_upc(prefix: str = "2", start: int = 0, used: set = None) -> str:
    """Generate a unique 12-digit UPC-A. Prefix defaults to '2' (in-store use)."""
    used = used or set()
    prefix = str(prefix).zfill(1)[:1]  # single digit prefix
    for _ in range(10000):  # safety
        # 10 remaining digits after prefix, before check
        body = f"{start:010d}"[-10:] if start else f"{random.randint(0, 9999999999):010d}"
        code11 = prefix + body
        check = calculate_upc_check_digit(code11)
        upc = code11 + check
        if upc not in used:
            used.add(upc)
            return upc
        start += 1
    raise RuntimeError("Could not generate unique UPC")


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Map input columns to template column names where possible."""
    rename = {}
    for col in df.columns:
        key = str(col).strip().lower()
        if key in COLUMN_MAP:
            rename[col] = COLUMN_MAP[key]
    return df.rename(columns=rename)


def load_inventory(path: Path) -> pd.DataFrame:
    """Load inventory from CSV or Excel."""
    if path.suffix.lower() in (".xlsx", ".xls"):
        df = pd.read_excel(path)
    else:
        df = pd.read_csv(path, comment="#")
    df = normalize_columns(df)
    if "Name" not in df.columns:
        raise ValueError("Inventory must contain a 'Name' column (or 'Item Name' / 'Item')")
    return df


def fill_template(template_path: Path, inventory: pd.DataFrame, output_path: Path,
                  prefix: str = "2", start: int = 0) -> int:
    """Copy blank template and fill Items sheet. Returns number of items written."""
    wb = load_workbook(template_path)
    if "Items" not in wb.sheetnames:
        raise ValueError("Template missing 'Items' sheet")

    ws = wb["Items"]
    # Clear existing data rows (keep header in row 1)
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=25):
        for cell in row:
            cell.value = None

    used_upcs = set()
    written = 0
    for idx, row in inventory.iterrows():
        excel_row = written + 2  # row 1 is header
        # Always leave Clover ID blank
        ws.cell(row=excel_row, column=1, value=None)

        # Map known columns
        col_index = {name: i + 1 for i, name in enumerate(ITEMS_COLUMNS)}
        for col_name in ITEMS_COLUMNS[1:]:  # skip Clover ID
            if col_name in row.index and pd.notna(row[col_name]):
                val = row[col_name]
                # Handle duplicate variant columns by taking first available
                ws.cell(row=excel_row, column=col_index[col_name], value=val)

        # Generate and write Product Code (UPC)
        upc = generate_upc(prefix=prefix, start=start + written, used=used_upcs)
        ws.cell(row=excel_row, column=col_index["Product Code"], value=upc)
        written += 1

    # Trim extra empty rows if we wrote fewer than the template's placeholder rows
    # (optional, keeps file clean)
    if written + 1 < ws.max_row:
        ws.delete_rows(written + 2, ws.max_row - written - 1)

    wb.save(output_path)
    return written


def main():
    parser = argparse.ArgumentParser(description="Clover Grove bulk UPC generator")
    parser.add_argument("input", type=Path, help="Inventory file (CSV or Excel)")
    parser.add_argument("-o", "--output", type=Path, default=Path("clover_inventory_with_upcs.xlsx"),
                        help="Output Clover template file")
    parser.add_argument("--template", type=Path,
                        default=Path(__file__).parent / "templates" / "Blank Template.xlsx",
                        help="Path to blank Clover template")
    parser.add_argument("--prefix", default="2", help="UPC prefix digit (default 2 for in-store)")
    parser.add_argument("--start", type=int, default=0, help="Starting number for sequential body")
    args = parser.parse_args()

    if not args.template.exists():
        print(f"Template not found: {args.template}", file=sys.stderr)
        sys.exit(1)
    if not args.input.exists():
        print(f"Input not found: {args.input}", file=sys.stderr)
        sys.exit(1)

    try:
        inventory = load_inventory(args.input)
        count = fill_template(args.template, inventory, args.output,
                              prefix=args.prefix, start=args.start)
        print(f"Success: wrote {count} items with UPCs to {args.output}")
        print("File is ready to upload to Clover dashboard.")
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
