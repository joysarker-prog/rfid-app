import io, os
from copy import copy
import openpyxl, pandas as pd, streamlit as st

st.set_page_config(page_title="RFID Template Generator", layout="wide")
st.title("RFID Sticker & Packing List Generator")

def find_template(name):
    for p in [os.path.join("templates", name), name]:
        if os.path.exists(p): return p
    raise FileNotFoundError(name)

def clean_val(v):
    if isinstance(v, (pd.Series, list, tuple)):
        v = v.iloc[0] if isinstance(v, pd.Series) and len(v) else (v[0] if len(v) else "")
    if v is None: return ""
    try:
        if pd.isna(v): return ""
    except Exception: pass
    return str(v) if isinstance(v, (dict, set)) else v

def clean_int(v):
    v = clean_val(v)
    try: return int(float(v)) if v != "" else 0
    except Exception: return 0

def get_col(row, cols):
    for c in cols:
        if c in row.index: return row.get(c)
    return ""

def safe_set(ws, r, c, val):
    val = clean_val(val)
    for mr in ws.merged_cells.ranges:
        if mr.min_row <= r <= mr.max_row and mr.min_col <= c <= mr.max_col:
            ws.cell(mr.min_row, mr.min_col).value = val
            return
    ws.cell(r, c).value = val

def shift_rows(ws, r1, r2, delta, max_c=9):
    if delta == 0: return
    data = {r: (ws.row_dimensions[r].height, [(ws.cell(r, c).value, copy(ws.cell(r, c).font), copy(ws.cell(r, c).fill), copy(ws.cell(r, c).border), copy(ws.cell(r, c).alignment), ws.cell(r, c).number_format) for c in range(1, max_c + 1)]) for r in range(r1, r2 + 1)}
    merges = [(m.min_row, m.min_col, m.max_row, m.max_col) for m in list(ws.merged_cells.ranges) if m.min_row >= r1 and m.max_row <= r2]
    for m in merges: ws.unmerge_cells(start_row=m[0], start_column=m[1], end_row=m[2], end_column=m[3])
    for r in range(r1, r2 + 1):
        for c in range(1, max_c + 1): ws.cell(r, c).value = None
    for r, (h, cells) in data.items():
        nr = r + delta
        if h is not None: ws.row_dimensions[nr].height = h
        for c, (val, fnt, fl, brd, al, nf) in enumerate(cells, 1):
            dst = ws.cell(nr, c)
            dst.value, dst.font, dst.fill, dst.border, dst.alignment, dst.number_format = val, fnt, fl, brd, al, nf
    for r_a, c_a, r_b, c_b in merges:
        ws.merge_cells(start_row=r_a + delta, start_column=c_a, end_row=r_b + delta, end_column=c_b)

sku_file = st.file_uploader("SKU明细.xlsx আপলোড করুন", type=["xlsx"])
master_file = st.file_uploader("RFID_Project_Financial_and_Production_Tracker.xlsx আপলোড করুন", type=["xlsx"])

if sku_file and master_file:
    df_sku = pd.read_excel(sku_file, sheet_name="Sheet0")
    df_sku.columns = [str(c).strip() for c in df_sku.columns]
    df_master = pd.read_excel(master_file, sheet_name="RFID Order & Production Tracker", header=4)
    df_master.columns = [str(c).strip() for c in df_master.columns]

    orders = df_master["Order ID"].dropna().astype(str).unique().tolist()
    selected = st.selectbox("Order ID সিলেক্ট করুন", orders)
    mr = df_master[df_master["Order ID"].astype(str) == selected].iloc[0]

    wb1 = openpyxl.load_workbook(find_template("Quanity Sticker.xxx (Template-1).xlsx"))
    ws1 = wb1["Sheet1"]
    if ws1.max_row > 1: ws1.delete_rows(2, ws1.max_row - 1)
    for i, (_, r) in enumerate(df_sku.iterrows(), 2):
        safe_set(ws1, i, 1, get_col(r, ["SKU条形码"]))
        safe_set(ws1, i, 2, get_col(r, ["颜色说明"]))
        safe_set(ws1, i, 3, get_col(r, ["尺码（文字）", "尺码(文字)", "尺码 (文字)"]))
        safe_set(ws1, i, 4, clean_int(get_col(r, ["RFID订单数量"])))
    out1 = io.BytesIO(); wb1.save(out1); out1.seek(0)

    wb2 = openpyxl.load_workbook(find_template("PL_JS_MIWHWH705G-00-KT01  RF-HNG-26-177  (2057) (Template-2).xlsx"))
    ws2 = wb2["Packing List"]
    ws2.sheet_view.view = "normal"

    for r_idx, key in [(5,"Client Name"), (8,"PO Number"), (9,"Order ID"), (10,"BD Order no"), (13,"Delivery Factory"), (14,"Delivery Address"), (15,"Contact Person Name"), (16,"Email"), (17,"Contact")]:
        safe_set(ws2, r_idx, 3, mr.get(key))
    safe_set(ws2, 9, 8, f"RFID {clean_val(mr.get('RFID Tag Type / Model'))}".strip())

    start_row, default_slots, n_sku = 21, 6, len(df_sku)
    delta = n_sku - default_slots
    if delta != 0: shift_rows(ws2, 27, ws2.max_row, delta)
    for r in range(start_row, start_row + default_slots):
        for c in range(1, 10): safe_set(ws2, r, c, None)

    for i in range(n_sku):
        curr = start_row + i
        if i >= default_slots:
            for c in range(1, 10):
                src, dst = ws2.cell(start_row, c), ws2.cell(curr, c)
                dst.font, dst.fill, dst.border, dst.alignment, dst.number_format = copy(src.font), copy(src.fill), copy(src.border), copy(src.alignment), src.number_format
        r = df_sku.iloc[i]
        safe_set(ws2, curr, 1, i + 1)
        safe_set(ws2, curr, 2, get_col(r, ["SKU", "SKU编号", "SKU编码", "SKU号", "款号"]))
        safe_set(ws2, curr, 3, get_col(r, ["颜色说明"]))
        safe_set(ws2, curr, 4, get_col(r, ["尺码（文字）", "尺码(文字)", "尺码 (文字)"]))
        safe_set(ws2, curr, 5, "")
        safe_set(ws2, curr, 6, get_col(r, ["SKU条形码"]))
        safe_set(ws2, curr, 7, clean_int(get_col(r, ["RFID订单数量"])))

    total_row = start_row + n_sku
    safe_set(ws2, total_row, 1, "TOTAL QUANTITY (PCS)")
    safe_set(ws2, total_row, 7, f"=SUM(G{start_row}:G{total_row - 1})" if n_sku > 0 else 0)
    safe_set(ws2, total_row, 8, "1 Carton")
    safe_set(ws2, 3, 9, f"=G{total_row}")

    hangtag_row = 31 + delta
    if ws2.cell(hangtag_row + 5, 6).value == "=E31":
        ws2.cell(hangtag_row + 5, 6).value = f"=E{hangtag_row}"

    out2 = io.BytesIO(); wb2.save(out2); out2.seek(0)
    c1, c2 = st.columns(2)
    c1.download_button("Download Template-1 (.xlsx)", out1, f"Sticker_{selected}.xlsx")
    c2.download_button("Download Template-2 (.xlsx)", out2, f"PL_{selected}.xlsx")
