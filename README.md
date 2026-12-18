# Clover Grove

One-stop shop for all things Clover POS related.

## Current Feature: Bulk UPC Generator

Takes an inventory list, generates a unique UPC-A (Product Code) for every item, and exports a file that **exactly matches** the official Clover Inventory Import/Export template (v2.0.0).

The blank template is used as the basis and is never modified. Output is a new filled copy.

### Template Structure (audited)

- **Instructions & Glossary** — documentation only
- **Items** (25 columns) — main sheet; Product Code is the UPC
- **Modifier Groups**
- **Categories**
- **Tax Rates**

Items columns (exact order):
`Clover ID, Name, Alternate Name, Description, Price, Price Type, Price Unit, Cost, Product Code, SKU, Quantity, Hidden?, Default tax rates?, Non-revenue item?, Cash discount?, Printer Labels, Modifier Groups, Categories, Tax Rates, Variant Attribute, Variant Option, Variant Attribute, Variant Option, Variant Attribute, Variant Option`

### Quick Start

```bash
pip install -r requirements.txt
python upc_generator.py sample_inventory.csv -o my_clover_import.xlsx
```

Options:
- `--prefix 2` (default) — in-store UPC prefix
- `--start 1000` — sequential body starting number
- `--template path/to/Blank Template.xlsx`

### Input Format

CSV or Excel. At minimum a `Name` column. Optional columns that map automatically:

- Name / Item Name
- Alternate Name
- Description
- Price, Price Type, Price Unit
- Cost
- SKU
- Quantity
- Hidden?, Default tax rates?, Non-revenue item?, Cash discount?
- Printer Labels, Modifier Groups, Categories, Tax Rates
- Variant Attribute / Variant Option (first pair is used if multiple)

Any unmapped columns are ignored. Clover ID is always left blank.

### Output

A valid `.xlsx` ready to upload to your Clover dashboard. All sheets from the blank template are preserved; only the Items sheet is populated with your data + generated UPCs.

### UPC Generation

- 12-digit UPC-A with correct check digit
- Default prefix `2` (reserved for in-store use)
- Guarantees uniqueness within the batch
- Sequential or random body depending on `--start`

---

Built for Clover Grove. Template version matched: v2.0.0.
