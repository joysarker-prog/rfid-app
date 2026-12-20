import io
import os
import re
from copy import copy
import openpyxl
import pandas as pd
import streamlit as st

st.set_page_config(page_title="RFID Template Generator", layout="wide")
st.title("RFID Sticker & Packing List Generator")

TEMPLATE_1_NAME = "Quanity Sticker.xxx (Template-1).xlsx"
TEMPLATE_2_NAME = "PL_JS_MIWHWH705G-00-KT01  RF-HNG-26-177  (2057) (Template-2).xlsx"
TRACKER_SHEET_NAME = "RFID Order & Production Tracker"


def find_template(name: str) -> str:
    for p in [os.path.join("templates", name), name]:
        if os.path.exists(p):
            return p
    # Fallback: match by Template-1 / Template-2 in root or templates
    tag = "Template-1" if "Template-1" in name else "Template-2"
    for folder in [".", "templates"]:
        if os.path.isdir(folder):
            for fn in os.listdir(folder):
                if fn.endswith(".xlsx") and tag in fn:
                    return os.path.join(folder, fn)
    raise FileNotFoundError(name)


def clean_val(v) -> str:
    if isinstance(v, (pd.Series, list, tuple)):
        v = v.iloc[0] if isinstance(v, pd.Series) and len(v) else (v[0] if len(v) else "")
    if v is None:
        return ""
    try:
        if pd.isna(v):
            return ""
    except Exception:
        pass
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, (dict, set)):
        return str(v)
    return str(v).strip()


def clean_int(v) -> int:
    s = clean_val(v)
    if not s:
        return 0
    s_num = re.sub(r"[^0-9.-]", "", s)
    try:
        return int(float(s_num))
    except Exception:
        return 0


def norm_key(k: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(k).lower())


def get_col(row: pd.Series, cols: list[str]) -> str:
    idx_map = {norm_key(c): c for c in row.index}
    for c in cols:
        if c in row.index:
            val = clean_val(row.get(c))
            if val != "":
                return val
        nk = norm_key(c)
        if nk in idx_map:
            val = clean_val(row.get(idx_map[nk]))
            if val != "":
                return val
    return ""


def is_merged_secondary(ws, r: int, c: int) -> bool:
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= r <= rng.max_row and rng.min_col <= c <= rng.max_col:
            return not (r == rng.min_row and c == rng.min_col)
    return False


def safe_set(ws, r: int, c: int, val) -> None:
    if is_merged_secondary(ws, r, c):
        return
    cell = ws.cell(r, c)
    if isinstance(val, str) and val.startswith("="):
        cell.value = val
        return
    # Keep long 15+ digit IDs as text so Excel/openpyxl never truncates precision
    if isinstance(val, str) and re.fullmatch(r"\d{15,}", val):
        cell.value = val
        cell.number_format = "@"
    else:
        cell.value = val


def copy_row_style(ws, src_row: int, dst_row: int, max_col: int = 9) -> None:
    if ws.row_dimensions[src_row].height is not None:
        ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height
    for c in range(1, max_col + 1):
        s = ws.cell(src_row, c)
        d = ws.cell(dst_row, c)
        if s.has_style:
            d.font = copy(s.font)
            d.fill = copy(s.fill)
            d.border = copy(s.border)
            d.alignment = copy(s.alignment)
            d.number_format = s.number_format


def shift_rows_with_merges(ws, start_row: int, delta: int, max_col: int = 9) -> None:
    if delta == 0:
        return
    max_row = ws.max_row

    # Collect merges at or below start_row
    affected_merges = []
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row >= start_row:
            affected_merges.append((rng.min_row, rng.min_col, rng.max_row, rng.max_col))
            ws.unmerge_cells(str(rng))

    if delta > 0:
        for r in range(max_row, start_row - 1, -1):
            copy_row_style(ws, r, r + delta, max_col=max_col)
            for c in range(1, max_col + 1):
                src = ws.cell(r, c)
                dst = ws.cell(r + delta, c)
                dst.value = src.value
                src.value = None
    else:
        for r in range(start_row, max_row + 1):
            src_r = r - delta
            if src_r <= max_row:
                copy_row_style(ws, src_r, r, max_col=max_col)
                for c in range(1, max_col + 1):
                    dst = ws.cell(r, c)
                    src = ws.cell(src_r, c)
                    dst.value = src.value
                    src.value = None
            else:
                for c in range(1, max_col + 1):
                    ws.cell(r, c).value = None

    for min_r, min_c, max_r, max_c in affected_merges:
        ws.merge_cells(
            start_row=min_r + delta,
            start_column=min_c,
            end_row=max_r + delta,
            end_column=max_c,
        )


def load_tracker_df(file_obj) -> pd.DataFrame:
    file_obj.seek(0)
    xls = pd.ExcelFile(file_obj)
    sheet = TRACKER_SHEET_NAME if TRACKER_SHEET_NAME in xls.sheet_names else xls.sheet_names[0]
    file_obj.seek(0)
    df = pd.read_excel(file_obj, sheet_name=sheet, header=4, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]

    # Also read exact raw strings via openpyxl for 15+ digit IDs if needed
    file_obj.seek(0)
    wb_raw = openpyxl.load_workbook(file_obj, data_only=True)
    ws_raw = wb_raw[sheet] if sheet in wb_raw.sheetnames else wb_raw.active
    header_row = 5
    col_map = {}
    for c in range(1, ws_raw.max_column + 1):
        hv = ws_raw.cell(header_row, c).value
        if hv is not None:
            col_map[norm_key(str(hv))] = c

    order_col_idx = col_map.get(norm_key("Order ID"))
    if order_col_idx:
        raw_lookup = {}
        for r in range(header_row + 1, ws_raw.max_row + 1):
            oid = clean_val(ws_raw.cell(r, order_col_idx).value)
            if not oid:
                continue
            row_dict = {}
            for key_name in ["Label Order", "PO Number", "BD Order no", "Brand", "Contact Phone", "Contact Person Name", "Delivery Factory", "Delivery Address", "Email"]:
                idx = col_map.get(norm_key(key_name))
                if idx:
                    rv = ws_raw.cell(r, idx).value
                    if rv is not None:
                        row_dict[key_name] = str(int(rv)) if isinstance(rv, float) and rv.is_integer() else str(rv).strip()
            raw_lookup[oid] = row_dict

        if "Order ID" in df.columns:
            for i, row in df.iterrows():
                oid = clean_val(row.get("Order ID"))
                if oid in raw_lookup:
                    for k, v in raw_lookup[oid].items():
                        if k in df.columns and v:
                            df.at[i, k] = v
    return df


def load_sku_df(file_obj) -> pd.DataFrame:
    file_obj.seek(0)
    xls = pd.ExcelFile(file_obj)
    file_obj.seek(0)
    df = pd.read_excel(file_obj, sheet_name=xls.sheet_names[0], dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def build_packing_list(sku_rows: list[dict], mr: pd.Series) -> bytes:
    tpl_path = find_template(TEMPLATE_2_NAME)
    wb = openpyxl.load_workbook(tpl_path)
    ws = wb["Packing List"] if "Packing List" in wb.sheetnames else wb.active
    ws.sheet_view.view = "normal"

    # Header mapping (Column C = 3)
    field_map = [
        (5, ["Brand", "Client Name"]),
        (6, ["Label Order"]),
        (8, ["PO Number"]),
        (9, ["Order ID"]),
        (10, ["BD Order no"]),
        (13, ["Delivery Factory"]),
        (14, ["Delivery Address"]),
        (15, ["Contact Person Name"]),
        (16, ["Email", "Email "]),
        (17, ["Contact Phone", "Contact"]),
    ]
    for r_idx, keys in field_map:
        val = get_col(mr, keys)
        if val != "":
            safe_set(ws, r_idx, 3, val)

    # Template table originally has rows 21..26 (6 rows), total row at 27
    tpl_start = 21
    tpl_total_row = 27
    tpl_capacity = tpl_total_row - tpl_start  # 6
    n_items = max(1, len(sku_rows))
    delta = n_items - tpl_capacity

    if delta != 0:
        shift_rows_with_merges(ws, tpl_total_row, delta, max_col=9)

    total_row = tpl_total_row + delta
    last_item_row = tpl_start + n_items - 1

    for idx in range(n_items):
        r = tpl_start + idx
        if idx > 0 and r <= last_item_row:
            copy_row_style(ws, tpl_start, r, max_col=9)
        item = sku_rows[idx] if idx < len(sku_rows) else {}
        safe_set(ws, r, 1, idx + 1)
        safe_set(ws, r, 2, get_col(pd.Series(item), ["SKU", "SKU Code", "Item Code"]))
        safe_set(ws, r, 3, get_col(pd.Series(item), ["Colour", "Color"]))
        safe_set(ws, r, 4, get_col(pd.Series(item), ["Size"]))
        safe_set(ws, r, 5, get_col(pd.Series(item), ["Age Group"]))
        safe_set(ws, r, 6, get_col(pd.Series(item), ["Barcode"]))
        safe_set(ws, r, 7, clean_int(get_col(pd.Series(item), ["Qty (PCS)", "Qty", "Quantity"])))
        safe_set(ws, r, 8, get_col(pd.Series(item), ["Carton No.", "Carton"]))
        safe_set(ws, r, 9, get_col(pd.Series(item), ["Remarks"]))

    safe_set(ws, total_row, 1, "TOTAL QUANTITY (PCS)")
    safe_set(ws, total_row, 7, f"=SUM(G{tpl_start}:G{last_item_row})")
    safe_set(ws, 3, 9, f"=G{total_row}")

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def build_sticker(sku_rows: list[dict], mr: pd.Series) -> bytes:
    tpl_path = find_template(TEMPLATE_1_NAME)
    wb = openpyxl.load_workbook(tpl_path)
    ws = wb.active
    ws.sheet_view.view = "normal"

    # Populate first/available rows if matching columns exist
    order_id = get_col(mr, ["Order ID"])
    brand = get_col(mr, ["Brand", "Client Name"])
    po_no = get_col(mr, ["PO Number"])
    if order_id:
        for r in range(1, min(ws.max_row + 1, 20)):
            for c in range(1, min(ws.max_column + 1, 10)):
                v = str(ws.cell(r, c).value or "")
                if "Order ID" in v and c + 1 <= ws.max_column:
                    safe_set(ws, r, c + 1, order_id)
                if "Brand" in v and c + 1 <= ws.max_column and brand:
                    safe_set(ws, r, c + 1, brand)
                if "PO" in v and c + 1 <= ws.max_column and po_no:
                    safe_set(ws, r, c + 1, po_no)

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


col1, col2 = st.columns(2)
with col1:
    sku_file = st.file_uploader("Upload SKU明细.xlsx", type=["xlsx"])
with col2:
    tracker_file = st.file_uploader("Upload RFID_Project_Financial_and_Production_Tracker.xlsx", type=["xlsx"])

if sku_file and tracker_file:
    df_sku = load_sku_df(sku_file)
    df_master = load_tracker_df(tracker_file)

    order_col = next((c for c in df_master.columns if norm_key(c) == "orderid"), None)
    if not order_col:
        st.error("Tracker ফাইলে 'Order ID' কলাম পাওয়া যায়নি।")
        st.stop()

    order_ids = [x for x in df_master[order_col].dropna().astype(str).map(str.strip).unique() if x]
    selected_order = st.selectbox("Select Order ID", order_ids)

    mr = df_master[df_master[order_col].astype(str).str.strip() == selected_order].iloc[0]

    sku_order_col = next((c for c in df_sku.columns if norm_key(c) in ("orderid", "customerorderno", "po")), None)
    if sku_order_col:
        matched_sku = df_sku[df_sku[sku_order_col].astype(str).str.strip() == selected_order]
        sku_rows = matched_sku.to_dict("records") if len(matched_sku) else df_sku.to_dict("records")
    else:
        sku_rows = df_sku.to_dict("records")

    with st.expander("Preview Mapped Tracker Row", expanded=True):
        preview_keys = ["Brand", "Label Order", "PO Number", "Order ID", "BD Order no", "Delivery Factory", "Contact Person Name", "Contact Phone", "Email"]
        st.json({k: get_col(mr, [k]) for k in preview_keys})

    pl_bytes = build_packing_list(sku_rows, mr)
    st_bytes = build_sticker(sku_rows, mr)

    d1, d2 = st.columns(2)
    with d1:
        st.download_button(
            "Download Template-2 Packing List (.xlsx)",
            data=pl_bytes,
            file_name=f"PL_{selected_order}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    with d2:
        st.download_button(
            "Download Template-1 Sticker (.xlsx)",
            data=st_bytes,
            file_name=f"Sticker_{selected_order}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
