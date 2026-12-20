import io
import os
import openpyxl
import pandas as pd
import streamlit as st

st.set_page_config(page_title="RFID Template Generator", layout="wide")
st.title("RFID Sticker & Packing List Generator")

def find_template(filename):
    for p in [os.path.join("templates", filename), filename]:
        if os.path.exists(p):
            return p
    raise FileNotFoundError(f"Template not found: {filename}")

def clean_val(val):
    if val is None or (isinstance(val, float) and pd.isna(val)) or pd.isna(val):
        return ""
    return val

def clean_int(val):
    v = clean_val(val)
    if v == "":
        return 0
    try:
        return int(float(v))
    except Exception:
        return 0

def get_col(row, candidates):
    for col in candidates:
        if col in row.index:
            return row.get(col)
    return ""

sku_file = st.file_uploader("SKU明细.xlsx আপলোড করুন", type=["xlsx"])
master_file = st.file_uploader("RFID_Project_Financial_and_Production_Tracker.xlsx আপলোড করুন", type=["xlsx"])

if sku_file and master_file:
    df_sku = pd.read_excel(sku_file, sheet_name="Sheet0")
    df_master = pd.read_excel(master_file, sheet_name="RFID Order & Production Tracker", header=4)

    order_list = df_master["Order ID"].dropna().astype(str).unique().tolist()
    selected_order = st.selectbox("Order ID সিলেক্ট করুন", order_list)
    master_row = df_master[df_master["Order ID"].astype(str) == selected_order].iloc[0]

    # Template 1
    wb1 = openpyxl.load_workbook(find_template("Quanity Sticker.xxx (Template-1).xlsx"))
    ws1 = wb1["Sheet1"]
    if ws1.max_row > 1:
        ws1.delete_rows(2, ws1.max_row - 1)

    for idx, r in df_sku.iterrows():
        row_num = idx + 2
        ws1.cell(row_num, 1, clean_val(get_col(r, ["SKU条形码", "SKU条形码 "])))
        ws1.cell(row_num, 2, clean_val(get_col(r, ["颜色说明", "颜色说明 "])))
        ws1.cell(row_num, 3, clean_val(get_col(r, ["尺码（文字）", "尺码 (文字) ", "尺码(文字)"])))
        ws1.cell(row_num, 4, clean_int(get_col(r, ["RFID订单数量", "RFID订单数量 "])))

    out1 = io.BytesIO()
    wb1.save(out1)
    out1.seek(0)

    # Template 2
    wb2 = openpyxl.load_workbook(find_template("PL_JS_MIWHWH705G-00-KT01  RF-HNG-26-177  (2057) (Template-2).xlsx"))
    ws2 = wb2["Packing List"]

    ws2["C5"] = clean_val(master_row.get("Client Name"))
    ws2["C8"] = clean_val(master_row.get("PO Number"))
    ws2["C9"] = clean_val(master_row.get("Order ID"))
    ws2["C10"] = clean_val(master_row.get("BD Order no"))
    ws2["H9"] = f"RFID {clean_val(master_row.get('RFID Tag Type / Model'))}".strip()
    ws2["C13"] = clean_val(master_row.get("Delivery Factory"))
    ws2["C14"] = clean_val(master_row.get("Delivery Address"))
    ws2["C15"] = clean_val(master_row.get("Contact Person Name"))
    ws2["C16"] = clean_val(master_row.get("Email"))
    ws2["C17"] = clean_val(master_row.get("Contact"))

    start_row = 21
    n_sku = len(df_sku)
    for r in range(start_row, 27):
        for c in range(1, 10):
            ws2.cell(r, c).value = None

    for i, (_, r) in enumerate(df_sku.iterrows()):
        curr = start_row + i
        sku_val = get_col(r, ["SKU", "SKU编号", "SKU编码", "SKU号"])
        ws2.cell(curr, 1, i + 1)
        ws2.cell(curr, 2, clean_val(sku_val))
        ws2.cell(curr, 3, clean_val(get_col(r, ["颜色说明", "颜色说明 "])))
        ws2.cell(curr, 4, clean_val(get_col(r, ["尺码（文字）", "尺码 (文字) ", "尺码(文字)"])))
        ws2.cell(curr, 6, clean_val(get_col(r, ["SKU条形码", "SKU条形码 "])))
        ws2.cell(curr, 7, clean_int(get_col(r, ["RFID订单数量", "RFID订单数量 "])))

    total_row = start_row + n_sku
    ws2.cell(total_row, 1, "TOTAL QUANTITY (PCS)")
    ws2.cell(total_row, 7, f"=SUM(G{start_row}:G{total_row - 1})")
    ws2.cell(total_row, 8, "1 Carton")
    ws2["I3"] = f"=G{total_row}"

    out2 = io.BytesIO()
    wb2.save(out2)
    out2.seek(0)

    c1, c2 = st.columns(2)
    with c1:
        st.download_button("Download Template-1 (.xlsx)", out1, f"Sticker_{selected_order}.xlsx")
    with c2:
        st.download_button("Download Template-2 (.xlsx)", out2, f"PL_{selected_order}.xlsx")
