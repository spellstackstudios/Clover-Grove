"""
Clover Grove Web App
Mobile-friendly Streamlit interface for the bulk UPC generator.
Works in any modern browser (desktop or phone).
"""

import io

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font

from upc_generator import (
    ITEMS_COLUMNS,
    generate_upc,
    normalize_columns,
)

def create_blank_template():
    """Create a workbook matching the official Clover template structure."""
    wb = Workbook()
    # Instructions & Glossary
    ws_instr = wb.active
    ws_instr.title = "Instructions & Glossary"
    ws_instr["A1"] = "Clover Inventory Import/Export"
    ws_instr["A1"].font = Font(bold=True)
    ws_instr["A2"] = "Instructions: Complete each tab of the sheet with inventory information. Once complete, upload your file to your dashboard. Note: All items may be edited after upload in your dashboard."
    ws_instr["A3"] = "Glossary"
    ws_instr["A4"] = "Term"
    ws_instr["B4"] = "Description"
    # Minimal glossary entries
    glossary = [
        ("Product code", "The universal product code (UPC) for an item."),
        ("Clover ID", "Leave blank."),
        ("Name", "The name of an item."),
    ]
    for i, (term, desc) in enumerate(glossary, start=5):
        ws_instr.cell(i, 1, term)
        ws_instr.cell(i, 2, desc)

    # Items
    ws_items = wb.create_sheet("Items")
    for col, header in enumerate(ITEMS_COLUMNS, start=1):
        ws_items.cell(1, col, header)
        ws_items.cell(1, col).font = Font(bold=True)

    # Other sheets
    for name, headers in [
        ("Modifier Groups", ["Modifier Group ID", "Modifier Group Name", "Pop up Automatically?", "Modifier", "Price", "Required Quantity", "Max Quantity"]),
        ("Categories", ["Category ID", "Category Name", "Subcategory Name", "Item Sort Order"]),
        ("Tax Rates", ["Tax Rate ID", "Name", "Tax Rate", "Tax Amount", "Default?"]),
    ]:
        ws = wb.create_sheet(name)
        for col, header in enumerate(headers, start=1):
            ws.cell(1, col, header)
            ws.cell(1, col).font = Font(bold=True)
    return wb

st.set_page_config(
    page_title="Clover Grove – UPC Generator",
    page_icon="🍀",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.title("🍀 Clover Grove")
st.subheader("Bulk UPC Generator for Clover POS")
st.caption("Upload inventory → generate UPCs → download official-style Clover template. Works on phone or desktop.")

with st.sidebar:
    st.header("Options")
    prefix = st.text_input("UPC Prefix", value="2", max_chars=1, help="Default 2 = in-store use")
    start_num = st.number_input("Starting number", min_value=0, value=0, step=1)
    st.markdown("---")
    st.info("Output matches the official Clover Inventory Import template structure.")

uploaded = st.file_uploader(
    "Upload inventory (CSV or Excel)",
    type=["csv", "xlsx", "xls"],
    help="Must contain at least a Name column. Other columns are mapped automatically.",
)

if uploaded is not None:
    try:
        if uploaded.name.endswith(".csv"):
            df = pd.read_csv(uploaded, comment="#")
        else:
            df = pd.read_excel(uploaded)
        df = normalize_columns(df)
        if "Name" not in df.columns:
            st.error("File must contain a 'Name' (or 'Item Name') column.")
            st.stop()

        st.success(f"Loaded {len(df)} items")
        st.dataframe(df.head(10), use_container_width=True)

        if st.button("Generate UPCs & Clover File", type="primary", use_container_width=True):
            with st.spinner("Generating UPCs and building template..."):
                wb = create_blank_template()
                ws = wb["Items"]
                used = set()
                written = 0
                col_index = {name: i + 1 for i, name in enumerate(ITEMS_COLUMNS)}

                for _, row in df.iterrows():
                    excel_row = written + 2
                    ws.cell(row=excel_row, column=1, value=None)
                    for col_name in ITEMS_COLUMNS[1:]:
                        if col_name in row.index and pd.notna(row[col_name]):
                            ws.cell(row=excel_row, column=col_index[col_name], value=row[col_name])
                    upc = generate_upc(prefix=prefix or "2", start=int(start_num) + written, used=used)
                    ws.cell(row=excel_row, column=col_index["Product Code"], value=upc)
                    written += 1

                output = io.BytesIO()
                wb.save(output)
                output.seek(0)

                st.success(f"Created file with {written} items and unique UPCs")
                st.download_button(
                    label="⬇️ Download Clover Inventory File",
                    data=output.getvalue(),
                    file_name="Clover_Inventory_with_UPCs.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
                st.caption("Upload this file directly to your Clover dashboard.")

    except Exception as e:
        st.error(f"Error: {e}")

else:
    st.info("Upload a CSV or Excel file to get started.")
    with st.expander("Sample format & column mapping"):
        st.markdown("""
        **Minimum:** a column named `Name` (or `Item Name`).

        **Automatically mapped columns:**
        - Alternate Name, Description, Price, Price Type, Price Unit
        - Cost, SKU, Quantity
        - Hidden?, Default tax rates?, Non-revenue item?, Cash discount?
        - Printer Labels, Modifier Groups, Categories, Tax Rates
        - Variant Attribute / Variant Option

        Clover ID is always left blank. Product Code is filled with the generated UPC.
        """)
