import io
import os
from copy import copy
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


def copy_cell_style(src, dst):
    if src.has_style:
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.number_format = src.number_format


def safe_set_cell(ws, row, col, value):
    val = clean_val(value)
    for mr in ws.merged_cells.ranges:
        if mr.min_row <= row <= mr.max_row and mr.min_col <= col <= mr.max_col:
            ws.cell(mr.min_row, mr.min_col).value = val
            return
    ws.cell(row, col).value = val


def shift_rows_with_merges(ws, start_row, end_row, delta, max_col=9):
    if delta == 0:
        return

    # Capture values, styles, row heights, and merges in [start_row..end_row]
    rows_data = {}
    row_heights = {}
    for r in range(start_row, end_row + 1):
        row_heights[r] = ws.row_dimensions[r].height
        rows_data[r] = []
        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            rows_data[r].append(
                {
                    "value": cell.value,
                    "font": copy(cell.font) if cell.has_style else None,
                    "fill": copy(cell.fill) if cell.has_style else None,
                    "border": copy(cell.border) if cell.has_style else None,
                    "alignment": copy(cell.alignment) if cell.has_style else None,
                    "number_format": cell.number_format,
                }
            )

    merges_to_move = []
    for mr in list(ws.merged_cells.ranges):
        if mr.min_row >= start_row and mr.max_row <= end_row:
            merges_to_move.append((mr.min_row, mr.min_col, mr.max_row, mr.max_col))
            ws.unmerge_cells(str(mr))

    # Clear old range
    for r in range(start_row, end_row + 1):
        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            cell.value = None

    # Write shifted range
    for r in range(start_row, end_row + 1):
        nr = r + delta
        if nr < 1:
            continue
        if row_heights[r] is not None:
            ws.row_dimensions[nr].height = row_heights[r]
        for c in range(1, max_col + 1):
            d = rows_data[r][c - 1]
            cell = ws.cell(nr, c)
            cell.value = d["value"]
            if d["font"] is not None:
                cell.font = d["font"]
                cell.fill = d["fill"]
                cell.border = d["border"]
                cell.alignment = d["alignment"]
                cell.number_format = d["number_format"]

    for min_r, min_c, max_r, max_c in merges_to_move:
        nr1, nr2 = min_r + delta, max_r + delta
        if nr1 >= 1 and nr2 >= 1:
            ws.merge_cells(start_row=nr1, start_column=min_c, end_row=nr2, end_column=max_c)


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
            ws1, row_num, 3, get_col(r, ["尺码（文字）", "尺码(文字)", "尺码 (文字)"]))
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
    ws2.sheet_view.view = "normal"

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
    default_slots = 6  # Template rows 21..26
    n_sku = len(df_sku)
    delta = n_sku - default_slots

    # Shift rows 27..max_row (TOTAL, ADDITIONAL ACCESSORY, APPROVAL) cleanly
    if delta != 0:
        shift_rows_with_merges(ws2, 27, ws2.max_row, delta, max_col=9)

    # Clear template rows 21..26 values before writing
    for r in range(start_row, start_row + default_slots):
        for c in range(1, 10):
            safe_set_cell(ws2, r, c, None)

    # Copy style from row 21 for extra rows if n_sku > default_slots
    for i in range(n_sku):
        curr = start_row + i
        if i >= default_slots:
            for c in range(1, 10):
                copy_cell_style(ws2.cell(start_row, c), ws2.cell(curr, c))

        r = df_sku.iloc[i]
        safe_set_cell(ws2, curr, 1, i + 1)
        safe_set_cell(
            ws2, curr, 2, get_col(r, ["SKU", "SKU编号", "SKU编码", "SKU号", "款号"])
        )
        safe_set_cell(ws2, curr, 3, get_col(r, ["颜色说明"]))
        safe_set_cell(
            ws2, curr, 4, get_col(r, ["尺码（文字）", "尺码(文字)", "尺码 (文字)"])
        )
        safe_set_cell(ws2, curr, 5, "")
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

    # Fix formula reference for Hangtag String row if shifted
    hangtag_row = 31 + delta
    if ws2.cell(hangtag_row + 5, 6).value == "=E31":
        ws2.cell(hangtag_row + 5, 6).value = f"=E{hangtag_row}"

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
