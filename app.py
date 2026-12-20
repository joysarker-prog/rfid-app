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
TRACKER_SHEET_NAME = "RFID Order & Production Tracker"


def find_template(name: str) -> str:
    for p in (os.path.join("templates", name), name):
        if os.path.exists(p):
            return p
    tag = "Template-1" if "Template-1" in name else "Template-2"
    for folder in (".", "templates"):
        if os.path.isdir(folder):
            for fn in os.listdir(folder):
                if fn.endswith(".xlsx") and tag in fn:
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


def safe_set(ws, r: int, c: int, val) -> None:
    if is_merged_secondary(ws, r, c):
        return
    cell = ws.cell(r, c)
    if isinstance(val, str) and val.startswith("="):
        cell.value = val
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
            start_row=min_r
