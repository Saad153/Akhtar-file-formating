import os
import shutil
import pandas as pd
import win32com.client as win32
from difflib import get_close_matches

# ==================================================
# FILES
# ==================================================
SHIPMENT_FILE = "Copy of Shipment Plan_13Dec25.xlsx"
TEMPLATE_FILE = "INV# MEXICO 3337 template.xls"
OUTPUT_FOLDER = "Generated_Invoices"

os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# ==================================================
# HELPERS
# ==================================================
def find_column(columns, target):
    """Find the closest matching column name, case-insensitive"""
    if target in columns:
        return target
    lowered = {c.lower(): c for c in columns}
    if target.lower() in lowered:
        return lowered[target.lower()]
    m = get_close_matches(target, columns, n=1, cutoff=0.8)
    return m[0] if m else None

# ==================================================
# LOAD SHIPMENT
# ==================================================
df = pd.read_excel(SHIPMENT_FILE)
df.columns = df.columns.astype(str).str.strip()

country_col = find_column(df.columns.tolist(), "Country")
df_mx = df[df[country_col].astype(str).str.lower() == "mexico"]

if df_mx.empty:
    raise Exception("❌ No Mexico data found")

# ==================================================
# HEADER CELLS (SAFE INPUT CELLS)
# ==================================================
HEADER_MAPPING = {
    "Style": "B6",
    "Wash": "B7",
    "TYPE": "F6",
    "PO#": "F7",
    "Brand": "B8",
    "Country": "F8"
}

# ==================================================
# TABLE SETTINGS
# ==================================================
TABLE_MAPPING = {
    "PO#": "A",
    "Style": "B",
    "Wash": "C",
    "TYPE": "D",
    "Brand": "E",
    "Country": "F",
    "Order Qty": "G",
    "CARTON QTY": "H"
}

# Define sections and where their table starts in template
SECTIONS = {
    "Boys": 14,     # Starting row for Boys section
    "Women": 40     # Starting row for Women section
}

# ==================================================
# OPEN EXCEL
# ==================================================
excel = win32.Dispatch("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False

# Copy template to output file
output_file = os.path.abspath(os.path.join(OUTPUT_FOLDER, "INV_MEXICO.xls"))
shutil.copy2(TEMPLATE_FILE, output_file)

wb = excel.Workbooks.Open(output_file)
ws = wb.Sheets(1)

# ==================================================
# FILL HEADERS
# ==================================================
first_row = df_mx.iloc[0]
for ship_col, cell in HEADER_MAPPING.items():
    col = find_column(df_mx.columns.tolist(), ship_col)
    if col:
        ws.Range(cell).Value = first_row[col]

# ==================================================
# FILL SECTIONS
# ==================================================
for section_name, start_row in SECTIONS.items():
    if "Section" not in df_mx.columns:
        raise Exception("❌ Data must have a 'Section' column indicating Boys/Women/etc.")

    section_df = df_mx[df_mx["Section"].str.lower() == section_name.lower()]
    if section_df.empty:
        continue

    for i, (_, row) in enumerate(section_df.iterrows()):
        excel_row = start_row + i
        for ship_col, col_letter in TABLE_MAPPING.items():
            col = find_column(df_mx.columns.tolist(), ship_col)
            if col:
                ws.Range(f"{col_letter}{excel_row}").Value = row[col]

# ==================================================
# SAVE & CLOSE
# ==================================================
wb.Save()
wb.Close()
excel.Quit()

print("✅ Invoice generated successfully with Boys and Women sections")
print(f"📄 Saved as: {output_file}")
print("🎯 Formatting and headings preserved exactly")
