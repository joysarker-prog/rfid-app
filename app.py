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
    if isinstance(val, (pd.Series, list, tuple)):
        if len(val) == 0:
            return ""
        val = val.iloc[0] if isinstance(val, pd.Series) else val[0]
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except Exception:
        pass
    if isinstance(val, (dict, set)):
        return str(val)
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


def safe_set_cell(ws, row, col, value):
    val = clean_val(value)
    for merged_range in ws.merged_cells.ranges:
        if (
            merged_range.min_row <= row <= merged_range.max_row
            and merged_range.min_col <= col <= merged_range.max_col
        ):
            ws.cell(merged_range.min_row, merged_range.min_col).value = val
            return
    ws.cell(row, col).value = val


sku_file = st.file_uploader("SKU明细.xlsx আপলোড করুন", type=["xlsx"])
master_file = st.file_uploader(
    "RFID_Project_Financial_and_Production_Tracker.xlsx আপলোড করুন", type=["xlsx"]
)

if sku_file and master_file:
    df_sku = pd.read_excel(sku_file, sheet_name="Sheet0")
    df_sku.columns = [str(c).strip() for c in df_sku.columns]

    df_master = pd.read_excel(
        master_file, sheet_name="RFID Order & Production Tracker", header=4
    )
    df_master.columns = [str(c).strip() for c in df_master.columns]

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
        safe_set_cell(ws1, row_num, 1, get_col(r, ["SKU条形码"]))
        safe_set_cell(ws1, row_num, 2, get_col(r, ["颜色说明"]))
        safe_set_cell(
            ws1, row_num, 3, get_col(r, ["尺码（文字）", "尺码(文字)", "尺码 (文字)"])
        )
        safe_set_cell(ws1, row_num, 4, clean_int(get_col(r, ["RFID订单数量"])))

    out1 = io.BytesIO()
    wb1.save(out1)
    out1.seek(0)

    # Template 2
    wb2 = openpyxl.load_workbook(
        find_template("PL_JS_MIWHWH705G-00-KT01  RF-HNG-26-177  (2057) (Template-2).xlsx")
    )
    ws2 = wb2["Packing List"]

    safe_set_cell(ws2, 5, 3, master_row.get("Client Name"))
    safe_set_cell(ws2, 8, 3, master_row.get("PO Number"))
    safe_set_cell(ws2, 9, 3, master_row.get("Order ID"))
    safe_set_cell(ws2, 10, 3, master_row.get("BD Order no"))
    safe_set_cell(
        ws2, 9, 8, f"RFID {clean_val(master_row.get('RFID Tag Type / Model'))}".strip()
    )
    safe_set_cell(ws2, 13, 3, master_row.get("Delivery Factory"))
    safe_set_cell(ws2, 14, 3, master_row.get("Delivery Address"))
    safe_set_cell(ws2, 15, 3, master_row.get("Contact Person Name"))
    safe_set_cell(ws2, 16, 3, master_row.get("Email"))
    safe_set_cell(ws2, 17, 3, master_row.get("Contact"))

    start_row = 21
    default_slots = 6
    n_sku = len(df_sku)

    if n_sku != default_slots:
        shift = n_sku - default_slots
        ws2.move_range(f"A27:I{ws2.max_row}", rows=shift, cols=0, translate=True)

    clear_end = max(start_row + n_sku, start_row + default_slots)
    for r in range(start_row, clear_end):
        for c in range(1, 10):
            safe_set_cell(ws2, r, c, None)

    for i, (_, r) in enumerate(df_sku.iterrows()):
        curr = start_row + i
        safe_set_cell(ws2, curr, 1, i + 1)
        safe_set_cell(
            ws2, curr, 2, get_col(r, ["SKU", "SKU编号", "SKU编码", "SKU号", "款号"])
        )
        safe_set_cell(ws2, curr, 3, get_col(r, ["颜色说明"]))
        safe_set_cell(
            ws2, curr, 4, get_col(r, ["尺码（文字）", "尺码(文字)", "尺码 (文字)"])
        )
        safe_set_cell(ws2, curr, 6, get_col(r, ["SKU条形码"]))
        safe_set_cell(ws2, curr, 7, clean_int(get_col(r, ["RFID订单数量"])))

    total_row = start_row + n_sku
    safe_set_cell(ws2, total_row, 1, "TOTAL QUANTITY (PCS)")
    if n_sku > 0:
        safe_set_cell(ws2, total_row, 7, f"=SUM(G{start_row}:G{total_row - 1})")
    else:
        safe_set_cell(ws2, total_row, 7, 0)
    safe_set_cell(ws2, total_row, 8, "1 Carton")
    safe_set_cell(ws2, 3, 9, f"=G{total_row}")

    out2 = io.BytesIO()
    wb2.save(out2)
    out2.seek(0)

    c1, c2 = st.columns(2)
    with c1:
        st.download_button(
            "Download Template-1 (.xlsx)", out1, f"Sticker_{selected_order}.xlsx"
        )
    with c2:
        st.download_button(
            "Download Template-2 (.xlsx)", out2, f"PL_{selected_order}.xlsx"
        )
