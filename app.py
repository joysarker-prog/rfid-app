import io
import os
import re
from copy import copy
import openpyxl
from openpyxl.styles import Font, PatternFill
import pandas as pd
import streamlit as st

st.set_page_config(page_title="RFID Template Generator", layout="wide")
st.title("RFID Sticker & Packing List Generator")

TEMPLATE_1_NAME = "Quanity Sticker.xxx (Template-1).xlsx"
TEMPLATE_2_NAME = "PL_JS_MIWHWH705G-00-KT01  RF-HNG-26-177  (2057) (Template-2).xlsx"
TEMPLATE_3_NAME = "Carton Sticker -Template 3.xlsx"
TRACKER_SHEET_NAME = "RFID Order & Production Tracker"
CARTON_SIZE_SEPARATOR = ", "


def find_template(name: str) -> str:
    for p in (os.path.join("templates", name), name):
        if os.path.exists(p):
            return p
    if "Template-1" in name:
        tag = "Template-1"
    elif "Template-2" in name:
        tag = "Template-2"
    else:
        tag = "Template 3"
    for folder in (".", "templates"):
        if os.path.isdir(folder):
            for fn in os.listdir(folder):
                if fn.endswith(".xlsx") and (tag in fn or ("Template-3" in fn and tag == "Template 3")):
                    return os.path.join(folder, fn)
    raise FileNotFoundError(name)


def clean_val(v) -> str:
    if isinstance(v, (pd.Series, list, tuple)):
        if isinstance(v, pd.Series):
            v = v.iloc[0] if len(v) else ""
        else:
            v = v[0] if len(v) else ""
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
    s = str(v).strip()
    return "" if s.lower() == "nan" else s


def clean_int(v):
    s = clean_val(v)
    if not s:
        return None
    s_num = re.sub(r"[^0-9.-]", "", s)
    if not s_num or s_num in ("-", ".", "-."):
        return None
    try:
        return int(float(s_num))
    except Exception:
        return None


def norm_key(k: str) -> str:
    return re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", str(k).lower())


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
    for c in cols:
        nk = norm_key(c)
        if not nk:
            continue
        for k, col_name in idx_map.items():
            if nk in k:
                val = clean_val(row.get(col_name))
                if val != "":
                    return val
    return ""


def pick_sku_val(item: dict, candidates: list[str]) -> str:
    norm_items = [(norm_key(k), clean_val(v)) for k, v in item.items()]
    norm_items = [(k, v) for k, v in norm_items if k and not k.startswith("unnamed") and v != ""]

    for cand in candidates:
        nk = norm_key(cand)
        for k, v in norm_items:
            if k == nk:
                return v

    for cand in candidates:
        nk = norm_key(cand)
        if not nk:
            continue
        for k, v in norm_items:
            if nk in k:
                return v
    return ""


def is_merged_secondary(ws, r: int, c: int) -> bool:
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= r <= rng.max_row and rng.min_col <= c <= rng.max_col:
            return not (r == rng.min_row and c == rng.min_col)
    return False


def get_merge_anchor(ws, r: int, c: int) -> tuple[int, int]:
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= r <= rng.max_row and rng.min_col <= c <= rng.max_col:
            return (rng.min_row, rng.min_col)
    return (r, c)


def safe_set(ws, r: int, c: int, val, force_text: bool = False) -> None:
    if is_merged_secondary(ws, r, c):
        return
    cell = ws.cell(r, c)
    if isinstance(val, str) and val.startswith("="):
        cell.value = val
        return
    if force_text:
        cell.value = "" if val is None else str(val)
        cell.number_format = "@"
        return
    if isinstance(val, str) and re.fullmatch(r"\d{15,}", val):
        cell.value = val
        cell.number_format = "@"
    else:
        cell.value = val


def copy_row_style(ws, src_row: int, dst_row: int, max_col: int = 9, fixed_height: float | None = None) -> None:
    if fixed_height is not None:
        ws.row_dimensions[dst_row].height = fixed_height
    elif ws.row_dimensions[src_row].height is not None:
        ws.row_dimensions[dst_row].height = min(ws.row_dimensions[src_row].height, 28)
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


def resolve_string_color(brand: str, order_id: str = "") -> str:
    b = (brand or "").strip().upper()
    oid = (order_id or "").strip().upper()
    if "SPAO" in b or oid.startswith("SP"):
        return "White"
    if "MIXXO" in b or oid.startswith("MI"):
        return "Black"
    return ""


def resolve_age_header(order_id: str, brand: str) -> str:
    oid = (order_id or "").strip().upper()
    b = (brand or "").strip().upper()

    if oid.startswith("MI") or "MIXXO" in b:
        return ""

    if oid.startswith("SP") or "SPAO" in b:
        style_part = oid.split("-", 1)[0] if oid else ""
        if "K" in style_part:
            return "Kids"
        return "Adult"

    return "Adult"


def load_tracker_df(file_obj) -> pd.DataFrame:
    file_obj.seek(0)
    xls = pd.ExcelFile(file_obj)
    sheet = TRACKER_SHEET_NAME if TRACKER_SHEET_NAME in xls.sheet_names else xls.sheet_names[0]

    file_obj.seek(0)
    df = pd.read_excel(file_obj, sheet_name=sheet, header=4, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]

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
        keys_to_pull = [
            "Label Order", "PO Number", "BD Order no", "Brand",
            "Contact Phone", "Contact Person Name", "Delivery Factory",
            "Delivery Address", "Email", "Carton No.", "Carton Number", "Carton", "CTN No.",
        ]
        for r in range(header_row + 1, ws_raw.max_row + 1):
            oid = clean_val(ws_raw.cell(r, order_col_idx).value)
            if not oid:
                continue
            row_dict = {}
            for key_name in keys_to_pull:
                nk = norm_key(key_name)
                idx = col_map.get(nk) or next((ci for k, ci in col_map.items() if nk and nk in k), None)
                if idx:
                    rv = ws_raw.cell(r, idx).value
                    if rv is not None:
                        row_dict[key_name] = (
                            str(int(rv)) if isinstance(rv, float) and rv.is_integer() else str(rv).strip()
                        )
            raw_lookup[oid] = row_dict

        if "Order ID" in df.columns:
            for i, row in df.iterrows():
                oid = clean_val(row.get("Order ID"))
                if oid in raw_lookup:
                    for k, v in raw_lookup[oid].items():
                        if v:
                            df.at[i, k] = v
    return df


def load_sku_df(file_obj) -> pd.DataFrame:
    file_obj.seek(0)
    wb_tmp = openpyxl.load_workbook(file_obj, read_only=True, data_only=True)
    sheet = wb_tmp.sheetnames[0]
    ws_tmp = wb_tmp[sheet]
    max_r = ws_tmp.max_row or 1
    wb_tmp.close()

    markers = {
        "sku", "skubarcode", "barcode", "color", "colour", "size",
        "qty", "qtypcs", "quantity", "orderid", "po", "ponumber",
        "颜色", "颜色说明", "颜色代码", "尺码", "尺码文字", "尺码代码", "尺码混合", "尺码inch",
        "数量", "rfid订单数量", "条码", "sku条形码", "款号",
    }

    header_row = 0
    best_score = -1
    limit = min(max_r, 12)
    for h in range(0, limit):
        try:
            file_obj.seek(0)
            tmp = pd.read_excel(file_obj, sheet_name=sheet, header=h, nrows=3, dtype=str)
        except Exception:
            break
        if tmp.empty:
            continue
        cols_norm = [norm_key(c) for c in tmp.columns if not str(c).startswith("Unnamed")]
        score = sum(1 for c in cols_norm if c in markers)
        if score > best_score:
            best_score = score
            header_row = h

    file_obj.seek(0)
    df = pd.read_excel(file_obj, sheet_name=sheet, header=header_row, dtype=str)
    df = df.dropna(how="all")
    df.columns = [str(c).strip() for c in df.columns]
    return df


def build_packing_list(sku_rows: list[dict], mr: pd.Series, fallback_carton: str = "") -> bytes:
    tpl_path = find_template(TEMPLATE_2_NAME)
    wb = openpyxl.load_workbook(tpl_path)
    ws = wb["Packing List"] if "Packing List" in wb.sheetnames else wb.active
    ws.sheet_view.view = "normal"

    brand_val = get_col(mr, ["Brand", "Client Name"])
    order_id_val = get_col(mr, ["Order ID"])
    string_color = resolve_string_color(brand_val, order_id_val)
    carton_tracker_val = (
        get_col(mr, ["Carton No.", "Carton Number", "Carton No", "CTN No.", "Carton"])
        or fallback_carton.strip()
    )

    age_header = resolve_age_header(order_id_val, brand_val)
    for r in range(1, 5):
        for c in range(1, 10):
            txt = str(ws.cell(r, c).value or "").strip().lower()
            if txt in ("adult", "kids", "kid"):
                ar, ac = get_merge_anchor(ws, r, c)
                ws.cell(ar, ac).value = age_header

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

    tpl_start = 21
    tpl_total_row = 27
    tpl_capacity = tpl_total_row - tpl_start
    n_items = max(1, len(sku_rows))
    delta = n_items - tpl_capacity

    if delta != 0:
        shift_rows_with_merges(ws, tpl_total_row, delta, max_col=9)

    total_row = tpl_total_row + delta
    last_item_row = tpl_start + n_items - 1

    white_fill = PatternFill(fill_type="solid", start_color="FFFFFF", end_color="FFFFFF")
    orange_total_fill = PatternFill(fill_type="solid", start_color="FCE4D6", end_color="FCE4D6")
    normal_h_font = Font(name="Calibri", size=11, bold=False, italic=False)

    for idx in range(n_items):
        r = tpl_start + idx
        if idx > 0 and r <= last_item_row:
            copy_row_style(ws, tpl_start, r, max_col=9, fixed_height=21)
        else:
            ws.row_dimensions[r].height = 21
        item = sku_rows[idx] if idx < len(sku_rows) else {}
        sku_carton = pick_sku_val(item, ["Carton No.", "Carton Number", "CTN", "Carton"]) or carton_tracker_val
        age_group_val = pick_sku_val(item, ["尺码 (混合)", "Age Group", "儿童年龄"])

        safe_set(ws, r, 1, idx + 1)
        safe_set(ws, r, 2, pick_sku_val(item, ["SKU", "SKU Code", "Item Code", "款号"]))
        safe_set(ws, r, 3, pick_sku_val(item, ["颜色说明", "Colour", "Color", "颜色代码", "颜色"]))
        safe_set(ws, r, 4, pick_sku_val(item, ["尺码（inch）", "尺码 (inch)", "尺码 (文字)", "尺码代码", "Size", "尺码"]))
        safe_set(ws, r, 5, age_group_val)
        safe_set(ws, r, 6, pick_sku_val(item, ["SKU条形码", "国家条形码", "Barcode", "SKU Barcode", "条码"]))
        qty_val = clean_int(pick_sku_val(item, ["RFID订单数量", "Qty (PCS)", "Quantity", "Qty", "数量"]))
        safe_set(ws, r, 7, qty_val)
        safe_set(ws, r, 8, sku_carton)
        safe_set(ws, r, 9, pick_sku_val(item, ["Remarks"]))

        h_cell = ws.cell(r, 8)
        h_cell.fill = copy(white_fill)
        h_cell.font = copy(normal_h_font)

    ws.row_dimensions[total_row].height = 24
    safe_set(ws, total_row, 1, "TOTAL QUANTITY (PCS)")
    safe_set(ws, total_row, 7, f"=SUM(G{tpl_start}:G{last_item_row})")
    if carton_tracker_val != "":
        safe_set(ws, total_row, 8, "1 Carton")
    h_tot = ws.cell(total_row, 8)
    h_tot.fill = copy(orange_total_fill)
    safe_set(ws, 3, 9, f"=G{total_row}")

    lock_row = None
    for r in range(total_row + 1, min(ws.max_row + 1, total_row + 10)):
        row_texts = [str(ws.cell(r, c).value or "").strip().lower() for c in range(1, 9)]
        if any("hangtag string" in t or "lock string" in t for t in row_texts):
            lock_row = r
            break
    if lock_row is None:
        lock_row = total_row + 4

    if lock_row <= ws.max_row:
        ws.row_dimensions[lock_row].height = 22
        if string_color:
            er, ec = get_merge_anchor(ws, lock_row, 5)
            ws.cell(er, ec).value = string_color
        g_ref = f"G{total_row}"
        lock_formula = (
            f"=IF({g_ref}<=0,0,"
            f"IF({g_ref}<=1000,{g_ref}+50,"
            f"IF({g_ref}<=3000,{g_ref}+150,"
            f"IF({g_ref}<=5000,{g_ref}+200,"
            f"IF({g_ref}<=10000,{g_ref}+250,{g_ref}+300)))))"
        )
        safe_set(ws, lock_row, 7, lock_formula)

        for r in range(lock_row + 1, min(ws.max_row + 1, lock_row + 10)):
            for c in range(1, 9):
                val = str(ws.cell(r, c).value or "").strip().lower()
                if val == "color":
                    target_c = c + 1 if c + 1 <= 9 else c
                    tr, tc = get_merge_anchor(ws, r, target_c)
                    ws.cell(tr, tc).value = f"=E{lock_row}"

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def build_sticker(sku_rows: list[dict], mr: pd.Series) -> bytes:
    tpl_path = find_template(TEMPLATE_1_NAME)
    wb = openpyxl.load_workbook(tpl_path)
    ws = wb.active
    ws.sheet_view.view = "normal"

    max_r = max(ws.max_row, len(sku_rows) + 1)
    for r in range(2, max_r + 1):
        for c in range(1, 5):
            ws.cell(r, c).value = None

    for idx, item in enumerate(sku_rows, start=2):
        ws.row_dimensions[idx].height = 20
        barcode = pick_sku_val(item, ["SKU条形码", "SKU Barcode", "国家条形码", "Barcode", "SKU", "条码", "款号"])
        color = pick_sku_val(item, ["颜色说明", "Color", "Colour", "颜色代码", "颜色"])
        size = pick_sku_val(item, ["尺码（inch）", "尺码 (inch)", "尺码 (文字)", "尺码代码", "尺码 (混合)", "Size", "尺码"])
        qty_val = clean_int(pick_sku_val(item, ["RFID订单数量", "Quantity", "Qty (PCS)", "Qty", "数量"]))
        safe_set(ws, idx, 1, barcode)
        safe_set(ws, idx, 2, color)
        safe_set(ws, idx, 3, size)
        safe_set(ws, idx, 4, qty_val)

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def build_carton_sticker(sku_rows: list[dict], mr: pd.Series, fallback_carton: str = "") -> bytes:
    tpl_path = find_template(TEMPLATE_3_NAME)
    wb = openpyxl.load_workbook(tpl_path)
    ws = wb["Sheet1"] if "Sheet1" in wb.sheetnames else wb.active
    ws.sheet_view.view = "normal"

    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    col_map = {str(h).strip(): idx + 1 for idx, h in enumerate(headers) if h is not None}

    order_qty_val = clean_int(
        get_col(mr, ["Order Qty", "Total Qty", "Order Quantity", "Qty"])
    )
    if order_qty_val is None:
        order_qty_val = sum(
            clean_int(pick_sku_val(it, ["RFID订单数量", "Quantity", "Qty (PCS)", "Qty", "数量"])) or 0
            for it in sku_rows
        )

    size_val = get_col(mr, ["Size", "Sizes"])
    if not size_val:
        seen = []
        for it in sku_rows:
            s = pick_sku_val(it, ["尺码（inch）", "尺码 (inch)", "尺码 (文字)", "尺码代码", "Size", "尺码"])
            if s and s not in seen:
                seen.append(s)
        size_val = CARTON_SIZE_SEPARATOR.join(seen)

    colour_val = get_col(mr, ["Colour", "Color", "Colours"])
    if not colour_val:
        seen = []
        for it in sku_rows:
            c = pick_sku_val(it, ["颜色说明", "Colour", "Color", "颜色代码", "颜色"])
            if c and c not in seen:
                seen.append(c)
        colour_val = ", ".join(seen)

    carton_no_val = (
        fallback_carton.strip()
        or get_col(mr, ["Carton No.", "Carton Number", "Carton No", "CTN No.", "Carton"])
    )

    row_data = {
        "Order ID": get_col(mr, ["Order ID"]),
        "Order Qty": order_qty_val,
        "Size": size_val,
        "Colour": colour_val,
        "Delivery Factory": get_col(mr, ["Delivery Factory"]),
        "Delivery Adress": get_col(mr, ["Delivery Adress", "Delivery Address"]),
        "Contact Phone": get_col(mr, ["Contact Phone", "Contact"]),
        "Carton No": carton_no_val,
    }

    for col_name, value in row_data.items():
        if col_name in col_map:
            safe_set(ws, 2, col_map[col_name], value, force_text=(col_name == "Size"))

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
        st.error("Tracker ফাইলে 'Order ID' কলাম পাওয়া যায়নি।")
        st.stop()

    order_ids = [x for x in df_master[order_col].dropna().astype(str).map(str.strip).unique() if x]
    selected_order = st.selectbox("Select Order ID", order_ids)
    mr = df_master[df_master[order_col].astype(str).str.strip() == selected_order].iloc[0]

    detected_carton = get_col(mr, ["Carton No.", "Carton Number", "Carton No", "CTN No.", "Carton"])
    fallback_carton = st.text_input("Carton No. (Master-এ না পেলে এখানে দিন)", value=detected_carton)

    sku_order_col = next(
        (c for c in df_sku.columns if norm_key(c) in ("orderid", "customerorderno", "po", "ponumber")),
        None,
    )
    if sku_order_col:
        matched_sku = df_sku[df_sku[sku_order_col].astype(str).str.strip() == selected_order]
        sku_rows = matched_sku.to_dict("records")
        if not sku_rows:
            sku_rows = df_sku.to_dict("records")
    else:
        sku_rows = df_sku.to_dict("records")

    with st.expander("Preview Mapped Tracker Row", expanded=True):
        preview_keys = [
            "Brand", "Label Order", "PO Number", "Order ID", "BD Order no",
            "Delivery Factory", "Contact Person Name", "Contact Phone", "Email",
            "Carton No.", "Carton Number", "Carton",
        ]
        preview_data = {k: get_col(mr, [k]) for k in preview_keys}
        preview_data["Resolved Carton No."] = fallback_carton
        preview_data["Hangtag String Color"] = resolve_string_color(
            preview_data.get("Brand", ""), preview_data.get("Order ID", "")
        )
        preview_data["Header Age Group"] = resolve_age_header(
            preview_data.get("Order ID", ""), preview_data.get("Brand", "")
        )
        st.json(preview_data)
        st.caption(f"SKU Columns: {list(df_sku.columns)} | Matched SKU Rows: {len(sku_rows)}")

    pl_bytes = build_packing_list(sku_rows, mr, fallback_carton=fallback_carton)
    st_bytes = build_sticker(sku_rows, mr)
    cs_bytes = build_carton_sticker(sku_rows, mr, fallback_carton=fallback_carton)

    d1, d2, d3 = st.columns(3)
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
    with d3:
        st.download_button(
            "Download Template-3 Carton Sticker (.xlsx)",
            data=cs_bytes,
            file_name=f"Carton_Sticker_{selected_order}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
