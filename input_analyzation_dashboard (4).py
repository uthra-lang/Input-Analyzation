"""
Input Analyzation Dashboard
============================

Streamlit app that implements the "Input Analyzation" pipeline for SG / MY / PH
markets, per the business logic spec.

Run with:
    streamlit run input_analyzation_dashboard.py

NOTES / ASSUMPTIONS (because exact source-file column names vary by report
export and were not all given verbatim in the spec):
  - Column-name lookups below use a small `find_col()` helper that does a
    case-insensitive "contains" match, so slightly different header text in
    your actual exports (e.g. "PIM Article #" vs "PIM Article#") will still
    resolve. If a required column truly can't be found, the app raises a
    clear error naming which file/column is missing so you can adjust the
    `find_col()` candidates list for your exact files.
  - Shopee SC report prep (ZIP of "Mass Update" sheets, merge all sheets,
    blank SKU -> Parent SKU) is implemented in `build_shopee_sc_report()`.
    Upload either a .zip (will be extracted and all sheets merged) or a
    single .xlsx/.csv that is already consolidated.
  - "End of Current Month" uses the real current date at run time.
  - Past Launch Years are hard-coded as specified: 2017-2025.
"""

import io
import os
import re
import zipfile
import tempfile
import calendar
from datetime import datetime, date

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

# --------------------------------------------------------------------------
# Constants
# --------------------------------------------------------------------------

PAST_LAUNCH_YEARS = {2017, 2018, 2019, 2020, 2021, 2022, 2023, 2024, 2025}

DUAL_SIZE_CODES = {
    "S/M", "L/XL", "M/L", "XXS/S", "XS/S", "S/S", "M/S", "L/S", "XL/S",
    "XXL/S", "XXS/L", "XS/L", "S/L", "L/L", "XL/L", "XXL/L",
}

INVALID_SIZE_CODES = {
    "12-2", "1-12", "10-11", "9-11.5", "12-1.5", "9-1.5",
}

NO_OFF_VALUES = {"NO", "OFF", "NO/OFF"}


def end_of_current_month() -> date:
    today = datetime.now().date()
    last_day = calendar.monthrange(today.year, today.month)[1]
    return date(today.year, today.month, last_day)


# --------------------------------------------------------------------------
# Generic helpers
# --------------------------------------------------------------------------

def read_any(file_bytes: bytes, filename: str, sheet_name=0) -> pd.DataFrame:
    """Read csv/xlsx/xls bytes into a DataFrame."""
    bio = io.BytesIO(file_bytes)
    ext = os.path.splitext(filename)[1].lower()
    if ext in (".csv", ".txt"):
        return pd.read_csv(bio)
    return pd.read_excel(bio, sheet_name=sheet_name)


def find_col(df: pd.DataFrame, candidates, required=True, context=""):
    """Case-insensitive 'contains' match for a column name from a list of
    candidate substrings. Returns the actual column name in df, or None."""
    cols = list(df.columns)
    lower_map = {str(c).strip().lower(): c for c in cols}

    # exact match first
    for cand in candidates:
        if cand.lower() in lower_map:
            return lower_map[cand.lower()]

    # contains match
    for cand in candidates:
        cand_l = cand.lower()
        for c in cols:
            if cand_l in str(c).strip().lower():
                return c

    if required:
        raise ValueError(
            f"Could not find a column matching {candidates} in {context}. "
            f"Available columns: {cols}"
        )
    return None


def to_date(val):
    if pd.isna(val) or val == "":
        return None
    if isinstance(val, (datetime, date)):
        return val.date() if isinstance(val, datetime) else val
    try:
        return pd.to_datetime(val).date()
    except Exception:
        return None


def style_underscore_insert(code: str) -> str:
    """Insert underscore before last 2 digits, keep leading/trailing zeros."""
    if code is None:
        return code
    s = str(code).strip()
    if len(s) <= 2:
        return s
    return s[:-2] + "_" + s[-2:]


def is_blank(val) -> bool:
    if val is None:
        return True
    if isinstance(val, float) and pd.isna(val):
        return True
    if pd.isna(val):
        return True
    return str(val).strip() == ""


# --------------------------------------------------------------------------
# Shopee SC report consolidation (handles Mass Update ZIP)
# --------------------------------------------------------------------------

def build_shopee_sc_report(uploaded_file) -> pd.DataFrame:
    """Accepts a Streamlit UploadedFile (zip, xlsx, or csv) and returns a
    consolidated Shopee SC report DataFrame with a unified 'SKU' column
    (Parent SKU used whenever SKU is blank) and 'EAN' / 'Product ID' style
    columns resolved via find_col at use-time."""
    filename = uploaded_file.name
    raw = uploaded_file.read()
    ext = os.path.splitext(filename)[1].lower()

    frames = []

    if ext == ".zip":
        with zipfile.ZipFile(io.BytesIO(raw)) as zf:
            for name in zf.namelist():
                if name.endswith("/") or name.startswith("__MACOSX"):
                    continue
                sub_ext = os.path.splitext(name)[1].lower()
                if sub_ext not in (".xlsx", ".xls", ".csv"):
                    continue
                content = zf.read(name)
                if sub_ext == ".csv":
                    df = pd.read_csv(io.BytesIO(content))
                    frames.append(df)
                else:
                    xls = pd.ExcelFile(io.BytesIO(content))
                    for sheet in xls.sheet_names:
                        df = xls.parse(sheet)
                        if not df.empty:
                            frames.append(df)
    else:
        if ext == ".csv":
            frames.append(pd.read_csv(io.BytesIO(raw)))
        else:
            xls = pd.ExcelFile(io.BytesIO(raw))
            for sheet in xls.sheet_names:
                df = xls.parse(sheet)
                if not df.empty:
                    frames.append(df)

    if not frames:
        return pd.DataFrame()

    merged = pd.concat(frames, ignore_index=True, sort=False)

    sku_col = find_col(merged, ["SKU"], required=False, context="Shopee SC report")
    parent_sku_col = find_col(
        merged, ["Parent SKU"], required=False, context="Shopee SC report"
    )

    if sku_col and parent_sku_col:
        merged["_ResolvedSKU"] = merged.apply(
            lambda r: r[parent_sku_col] if is_blank(r[sku_col]) else r[sku_col],
            axis=1,
        )
    elif sku_col:
        merged["_ResolvedSKU"] = merged[sku_col]
    elif parent_sku_col:
        merged["_ResolvedSKU"] = merged[parent_sku_col]

    return merged


# --------------------------------------------------------------------------
# Step 1 & 2: Base data + Launch Date / Marketplace mapping
# --------------------------------------------------------------------------

def build_base_dataframe(country: str, content_df: pd.DataFrame, ecom_df: pd.DataFrame) -> pd.DataFrame:
    color_no_col = find_col(content_df, ["Color No"], context="Content File")
    ean_col = find_col(content_df, ["EAN"], context="Content File")

    base = content_df[[color_no_col, ean_col]].copy()
    base.columns = ["Color No", "EAN"]
    base = base.drop_duplicates()

    if country == "PH":
        join_key_content = find_col(content_df, ["PIM Article#", "PIM Article #", "PIM Article"],
                                     context="Content File (PIM Article#)")
        join_key_ecom = find_col(ecom_df, ["PIM Article#", "PIM Article #", "PIM Article"],
                                  context="Ecom Tracker (PIM Article#)")
    else:
        # SG and MY both join on Style#
        join_key_content = find_col(content_df, ["Style#", "Style #", "Style No", "Style no."],
                                     context="Content File (Style#)")
        join_key_ecom = find_col(ecom_df, ["Style#", "Style #", "Style No", "Style no."],
                                  context="Ecom Tracker (Style#)")

    content_key_df = content_df[[color_no_col, ean_col, join_key_content]].copy()
    content_key_df.columns = ["Color No", "EAN", "_JoinKey"]

    base = base.merge(content_key_df.drop_duplicates(), on=["Color No", "EAN"], how="left")

    if country == "PH":
        launch_col = find_col(ecom_df, ["Launch Date"], context="Ecom Tracker")
        laz_col = find_col(ecom_df, ["Lazada"], context="Ecom Tracker")
        shp_col = find_col(ecom_df, ["Shopee"], context="Ecom Tracker")
        zal_col = find_col(ecom_df, ["Zalora"], context="Ecom Tracker")

        ecom_sub = ecom_df[[join_key_ecom, launch_col, laz_col, shp_col, zal_col]].copy()
        ecom_sub.columns = ["_JoinKey", "Launch Date", "Lazada", "Shopee", "Zalora"]
        base = base.merge(ecom_sub.drop_duplicates(subset=["_JoinKey"]), on="_JoinKey", how="left")

    elif country == "SG":
        launch_col = find_col(ecom_df, ["Launch Date"], context="Ecom Tracker")
        laz_col = find_col(ecom_df, ["Lazada"], context="Ecom Tracker")
        shp_col = find_col(ecom_df, ["Shopee"], context="Ecom Tracker")
        zal_col = find_col(ecom_df, ["Zalora"], context="Ecom Tracker")

        ecom_sub = ecom_df[[join_key_ecom, launch_col, laz_col, shp_col, zal_col]].copy()
        ecom_sub.columns = ["_JoinKey", "Launch Date", "Lazada", "Shopee", "Zalora"]
        base = base.merge(ecom_sub.drop_duplicates(subset=["_JoinKey"]), on="_JoinKey", how="left")

    else:  # MY
        sl_launch_col = find_col(ecom_df, ["Shopee & Lazada Launch Date", "Shopee & Lazada Launch Dates"],
                                  context="Ecom Tracker")
        tz_launch_col = find_col(ecom_df, ["TikTok & Zalora Launch Date", "TikTok & Zalora Launch Dates"],
                                  context="Ecom Tracker")
        laz_col = find_col(ecom_df, ["Lazada"], context="Ecom Tracker")
        shp_col = find_col(ecom_df, ["Shopee"], context="Ecom Tracker")
        zal_col = find_col(ecom_df, ["Zalora"], context="Ecom Tracker")
        tt_col = find_col(ecom_df, ["TikTok"], context="Ecom Tracker")

        ecom_sub = ecom_df[[join_key_ecom, sl_launch_col, tz_launch_col, laz_col, shp_col, zal_col, tt_col]].copy()
        ecom_sub.columns = ["_JoinKey", "Shopee & Lazada Launch Dates", "TikTok & Zalora Launch Dates",
                             "Lazada", "Shopee", "Zalora", "TikTok"]
        base = base.merge(ecom_sub.drop_duplicates(subset=["_JoinKey"]), on="_JoinKey", how="left")

    base = base.drop(columns=["_JoinKey"], errors="ignore")
    return base


# --------------------------------------------------------------------------
# Step 3: Quantity calculation
# --------------------------------------------------------------------------

def compute_quantity_ph(content_df: pd.DataFrame, inventory_df: pd.DataFrame) -> pd.DataFrame:
    """Returns DataFrame[Color No, Quantity]."""
    content_ean_col = find_col(content_df, ["EAN"], context="Content File")
    content_color_col = find_col(content_df, ["Color No"], context="Content File")
    inv_ean_col = find_col(inventory_df, ["EAN"], context="Inventory File")
    inv_qty_col = find_col(inventory_df, ["Avail_Qty", "Avail Qty", "Available Qty"], context="Inventory File")

    ean_to_color = content_df[[content_ean_col, content_color_col]].copy()
    ean_to_color.columns = ["EAN", "Color No"]

    inv = inventory_df[[inv_ean_col, inv_qty_col]].copy()
    inv.columns = ["EAN", "Avail_Qty"]
    inv["Avail_Qty"] = pd.to_numeric(inv["Avail_Qty"], errors="coerce").fillna(0)

    merged = inv.merge(ean_to_color, on="EAN", how="left")
    qty = merged.groupby("Color No", dropna=True)["Avail_Qty"].sum().reset_index()
    qty.columns = ["Color No", "Quantity"]
    return qty


def compute_quantity_my(inventory_df: pd.DataFrame) -> pd.DataFrame:
    """Returns DataFrame[Color No, Quantity] using underscore-inserted Style."""
    style_col = find_col(inventory_df, ["Style"], context="Inventory File")
    qty_col = find_col(inventory_df, ["QtyAvailable", "Qty Available"], context="Inventory File")

    inv = inventory_df[[style_col, qty_col]].copy()
    inv.columns = ["Style", "QtyAvailable"]
    inv["QtyAvailable"] = pd.to_numeric(inv["QtyAvailable"], errors="coerce").fillna(0)
    inv["Color No"] = inv["Style"].apply(style_underscore_insert)

    qty = inv.groupby("Color No", dropna=True)["QtyAvailable"].sum().reset_index()
    qty.columns = ["Color No", "Quantity"]
    return qty


def compute_quantity_sg(inventory_df: pd.DataFrame) -> pd.DataFrame:
    """Returns DataFrame[Color No, Quantity] using underscore-inserted RETAIL_PROD."""
    retail_col = find_col(inventory_df, ["RETAIL_PROD"], context="Inventory File")
    qty_col = find_col(inventory_df, ["QTY"], context="Inventory File")

    inv = inventory_df[[retail_col, qty_col]].copy()
    inv.columns = ["RETAIL_PROD", "QTY"]
    inv["QTY"] = pd.to_numeric(inv["QTY"], errors="coerce").fillna(0)
    inv["Color No"] = inv["RETAIL_PROD"].apply(style_underscore_insert)

    qty = inv.groupby("Color No", dropna=True)["QTY"].sum().reset_index()
    qty.columns = ["Color No", "Quantity"]
    return qty


# --------------------------------------------------------------------------
# Step 4: Marketplace status determination
# --------------------------------------------------------------------------

def lazada_status(ean, current_val, launch_dt, qty, sc_lookup: dict) -> str:
    pid = sc_lookup.get(ean)
    cur = "" if is_blank(current_val) else str(current_val).strip()

    if pid:
        return pid
    if cur.upper() in NO_OFF_VALUES:
        return cur  # retain NO/OFF (pid already checked above)
    if launch_dt and launch_dt > end_of_current_month():
        return "Future Launch"
    if launch_dt and launch_dt.year in PAST_LAUNCH_YEARS and (qty == 0 or qty is None):
        return "No Stock Listing"
    return "To List"


def shopee_status(ean, current_val, launch_dt, qty, sc_lookup: dict) -> str:
    # identical priority logic to Lazada, just a separate function for clarity
    return lazada_status(ean, current_val, launch_dt, qty, sc_lookup)


def zalora_status(ean, current_val, launch_dt, qty, sc_lookup: dict) -> str:
    """sc_lookup maps EAN -> Shopsku (may be '' for blank)."""
    cur = "" if is_blank(current_val) else str(current_val).strip()
    matched = ean in sc_lookup

    if matched:
        shopsku = sc_lookup.get(ean)
        if not is_blank(shopsku):
            return str(shopsku).strip()
        # EAN matched but shopsku blank
        if cur.upper() in NO_OFF_VALUES:
            return "QC Pending/Rejection"
        return "QC Pending/Rejection"

    if cur.upper() in NO_OFF_VALUES:
        return cur
    if launch_dt and launch_dt > end_of_current_month():
        return "Future Launch"
    if launch_dt and launch_dt.year in PAST_LAUNCH_YEARS and (qty == 0 or qty is None):
        return "No Stock Listing"
    return "To List"


def tiktok_status(ean, current_val, launch_dt, qty, active_lookup: dict, inactive_lookup: dict) -> str:
    pid = active_lookup.get(ean) or inactive_lookup.get(ean)
    cur = "" if is_blank(current_val) else str(current_val).strip()

    if pid:
        return pid
    if cur.upper() in NO_OFF_VALUES:
        return cur
    if launch_dt and launch_dt > end_of_current_month():
        return "Future Launch"
    if launch_dt and launch_dt.year in PAST_LAUNCH_YEARS and (qty == 0 or qty is None):
        return "No Stock Listing"
    return "To List"


def build_ean_pid_lookup(sc_df: pd.DataFrame, ean_candidates, pid_candidates) -> dict:
    ean_col = find_col(sc_df, ean_candidates, context="SC Report (EAN)")
    pid_col = find_col(sc_df, pid_candidates, context="SC Report (Product ID)")
    lookup = {}
    for _, row in sc_df[[ean_col, pid_col]].dropna(subset=[ean_col]).iterrows():
        lookup[row[ean_col]] = row[pid_col]
    return lookup


def build_ean_shopsku_lookup(sc_df: pd.DataFrame) -> dict:
    ean_col = find_col(sc_df, ["EAN"], context="Zalora SC Report (EAN)")
    shopsku_col = find_col(sc_df, ["Shopsku", "Shop SKU", "ShopSKU"], context="Zalora SC Report (Shopsku)")
    lookup = {}
    for _, row in sc_df[[ean_col, shopsku_col]].iterrows():
        if not is_blank(row[ean_col]):
            lookup[row[ean_col]] = row[shopsku_col]
    return lookup


def apply_statuses(country: str, df: pd.DataFrame, sc_reports: dict) -> pd.DataFrame:
    df = df.copy()

    if country in ("SG", "PH"):
        laz_lookup = build_ean_pid_lookup(sc_reports["lazada"], ["EAN"], ["Product ID", "ProductID", "PID"])
        shp_lookup = build_ean_pid_lookup(sc_reports["shopee"], ["EAN"], ["Product ID", "ProductID", "PID"])
        zal_lookup = build_ean_shopsku_lookup(sc_reports["zalora"])

        statuses_laz, statuses_shp, statuses_zal = [], [], []
        for _, row in df.iterrows():
            ean = row["EAN"]
            launch_dt = to_date(row.get("Launch Date"))
            qty = row.get("Quantity") or 0

            statuses_laz.append(lazada_status(ean, row.get("Lazada"), launch_dt, qty, laz_lookup))
            statuses_shp.append(shopee_status(ean, row.get("Shopee"), launch_dt, qty, shp_lookup))
            statuses_zal.append(zalora_status(ean, row.get("Zalora"), launch_dt, qty, zal_lookup))

        df["Lazada Status"] = statuses_laz
        df["Shopee Status"] = statuses_shp
        df["Zalora Status"] = statuses_zal

    else:  # MY
        laz_lookup = build_ean_pid_lookup(sc_reports["lazada"], ["EAN"], ["Product ID", "ProductID", "PID"])
        shp_lookup = build_ean_pid_lookup(sc_reports["shopee"], ["EAN"], ["Product ID", "ProductID", "PID"])
        zal_lookup = build_ean_shopsku_lookup(sc_reports["zalora"])
        tt_active_lookup = build_ean_pid_lookup(sc_reports["tiktok_active"], ["EAN"],
                                                 ["Product ID", "ProductID", "PID"]) if sc_reports.get(
            "tiktok_active") is not None else {}
        tt_inactive_lookup = build_ean_pid_lookup(sc_reports["tiktok_inactive"], ["EAN"],
                                                   ["Product ID", "ProductID", "PID"]) if sc_reports.get(
            "tiktok_inactive") is not None else {}

        statuses_laz, statuses_shp, statuses_zal, statuses_tt = [], [], [], []
        for _, row in df.iterrows():
            ean = row["EAN"]
            sl_launch = to_date(row.get("Shopee & Lazada Launch Dates"))
            tz_launch = to_date(row.get("TikTok & Zalora Launch Dates"))
            qty = row.get("Quantity") or 0

            statuses_laz.append(lazada_status(ean, row.get("Lazada"), sl_launch, qty, laz_lookup))
            statuses_shp.append(shopee_status(ean, row.get("Shopee"), sl_launch, qty, shp_lookup))
            statuses_zal.append(zalora_status(ean, row.get("Zalora"), tz_launch, qty, zal_lookup))
            statuses_tt.append(tiktok_status(ean, row.get("TikTok"), tz_launch, qty,
                                              tt_active_lookup, tt_inactive_lookup))

        df["Lazada Status"] = statuses_laz
        df["Shopee Status"] = statuses_shp
        df["Zalora Status"] = statuses_zal
        df["TikTok Status"] = statuses_tt

    return df


# --------------------------------------------------------------------------
# Step 5: Input subsheet — validation
# --------------------------------------------------------------------------

def status_columns_for(country: str):
    if country == "MY":
        return ["Lazada Status", "Shopee Status", "Zalora Status", "TikTok Status"]
    return ["Lazada Status", "Shopee Status", "Zalora Status"]


def build_input_sheet(country: str, analyzation_df: pd.DataFrame, content_df: pd.DataFrame,
                       ecom_df: pd.DataFrame) -> pd.DataFrame:
    status_cols = status_columns_for(country)

    to_list_eans = set()
    for col in status_cols:
        to_list_eans.update(analyzation_df.loc[analyzation_df[col] == "To List", "EAN"].tolist())

    input_df = content_df[content_df[find_col(content_df, ["EAN"], context="Content File")].isin(to_list_eans)].copy()
    input_df = input_df.drop_duplicates(subset=[find_col(content_df, ["EAN"], context="Content File")])

    title_col = find_col(content_df, ["Regional Display Name (English)", "Regional Display Name"],
                          required=False, context="Content File")
    desc_col = find_col(content_df, ["Long Description (English)", "Long Description"],
                         required=False, context="Content File")
    size_col = find_col(content_df, ["Print Size Code (UK)", "Print Size Code"],
                         required=False, context="Content File")
    division_col = find_col(content_df, ["Product Division"], required=False, context="Content File")
    color_no_col = find_col(content_df, ["Color No"], context="Content File")

    rrp_country_candidates = {
        "PH": ["PH EC RRP"],
        "MY": ["MY RRP"],
        "SG": ["SG RRP"],
    }
    rrp_col_ecom = find_col(ecom_df, rrp_country_candidates[country], required=False,
                             context="Ecom Tracker (RRP)")
    ecom_color_col = find_col(ecom_df, ["Color No"], required=False, context="Ecom Tracker")

    rrp_lookup = {}
    if rrp_col_ecom and ecom_color_col:
        for _, row in ecom_df[[ecom_color_col, rrp_col_ecom]].iterrows():
            rrp_lookup[row[ecom_color_col]] = row[rrp_col_ecom]

    missing_list, dual_size_flags, invalid_size_flags = [], [], []

    for _, row in input_df.iterrows():
        missing_parts = []

        if title_col and is_blank(row.get(title_col)):
            missing_parts.append("Title")
        if desc_col and is_blank(row.get(desc_col)):
            missing_parts.append("Long Desc")

        size_val = str(row.get(size_col)).strip() if size_col else ""
        if size_col and (is_blank(row.get(size_col)) or size_val == "-"):
            missing_parts.append("Size")

        rrp_val = rrp_lookup.get(row.get(color_no_col))
        if is_blank(rrp_val):
            missing_parts.append("RRP")

        missing_list.append(("Missing : " + ", ".join(missing_parts)) if missing_parts else "")

        is_apparel = division_col and str(row.get(division_col)).strip().lower() == "apparel"
        dual_size_flags.append(bool(is_apparel and size_val in DUAL_SIZE_CODES))
        invalid_size_flags.append(bool(size_val in INVALID_SIZE_CODES))

    input_df["Missing Details"] = missing_list
    input_df["_DualSize"] = dual_size_flags
    input_df["_InvalidSize"] = invalid_size_flags

    final_status = []
    for _, row in input_df.iterrows():
        if row["Missing Details"]:
            final_status.append(row["Missing Details"])
        elif row["_DualSize"]:
            final_status.append("Skipped : Dual Size")
        elif row["_InvalidSize"]:
            final_status.append("To List, Skipped : Invalid Size")
        else:
            final_status.append("To List")

    input_df["Final Status"] = final_status
    input_df = input_df.drop(columns=["_DualSize", "_InvalidSize"])
    return input_df


def push_final_status_back(country: str, analyzation_df: pd.DataFrame, input_df: pd.DataFrame) -> pd.DataFrame:
    """Update marketplace status columns in analyzation_df for rows currently
    'To List', using input_df's Final Status."""
    df = analyzation_df.copy()
    ean_col = "EAN"
    input_ean_col = find_col(input_df, ["EAN"], context="Input Sheet")

    final_lookup = dict(zip(input_df[input_ean_col], input_df["Final Status"]))
    status_cols = status_columns_for(country)

    for idx, row in df.iterrows():
        ean = row[ean_col]
        if ean not in final_lookup:
            continue
        new_status = final_lookup[ean]
        for col in status_cols:
            if row[col] == "To List":
                df.at[idx, col] = new_status

    return df


# --------------------------------------------------------------------------
# Excel writer (styled, two-sheet workbook)
# --------------------------------------------------------------------------

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True)
THIN_BORDER = Border(*(Side(style="thin", color="CCCCCC"),) * 4)


def style_sheet(ws: Worksheet, df: pd.DataFrame):
    ws.append(list(df.columns))
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER

    for _, row in df.iterrows():
        ws.append(list(row))

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = THIN_BORDER

    for i, col in enumerate(df.columns, start=1):
        max_len = max([len(str(col))] + [len(str(v)) for v in df[col].astype(str).tolist()])
        ws.column_dimensions[get_column_letter(i)].width = min(max(max_len + 2, 12), 45)

    ws.freeze_panes = "A2"


def write_output_workbook(country: str, analyzation_df: pd.DataFrame, input_df: pd.DataFrame) -> bytes:
    if country == "MY":
        analyzation_cols = ["Color No", "EAN", "Shopee & Lazada Launch Dates", "TikTok & Zalora Launch Dates",
                             "Lazada", "Shopee", "Zalora", "TikTok", "Quantity",
                             "Lazada Status", "Shopee Status", "Zalora Status", "TikTok Status"]
    else:
        analyzation_cols = ["Color No", "EAN", "Launch Date", "Lazada", "Shopee", "Zalora", "Quantity",
                             "Lazada Status", "Shopee Status", "Zalora Status"]

    for col in analyzation_cols:
        if col not in analyzation_df.columns:
            analyzation_df[col] = ""

    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Input Analyzation"
    style_sheet(ws1, analyzation_df[analyzation_cols])

    ws2 = wb.create_sheet("Input")
    style_sheet(ws2, input_df)

    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


# --------------------------------------------------------------------------
# End-to-end pipeline
# --------------------------------------------------------------------------

def run_pipeline(country: str, files: dict) -> bytes:
    content_df = read_any(files["content"].getvalue(), files["content"].name)
    ecom_df = read_any(files["ecom"].getvalue(), files["ecom"].name)
    inventory_df = read_any(files["inventory"].getvalue(), files["inventory"].name)

    base = build_base_dataframe(country, content_df, ecom_df)

    if country == "PH":
        qty_df = compute_quantity_ph(content_df, inventory_df)
    elif country == "MY":
        qty_df = compute_quantity_my(inventory_df)
    else:
        qty_df = compute_quantity_sg(inventory_df)

    base = base.merge(qty_df, on="Color No", how="left")
    base["Quantity"] = pd.to_numeric(base["Quantity"], errors="coerce").fillna(0)

    sc_reports = {
        "lazada": read_any(files["lazada"].getvalue(), files["lazada"].name),
        "shopee": build_shopee_sc_report(files["shopee"]),
        "zalora": read_any(files["zalora"].getvalue(), files["zalora"].name),
    }
    if country == "MY":
        sc_reports["tiktok_active"] = (
            read_any(files["tiktok_active"].getvalue(), files["tiktok_active"].name)
            if files.get("tiktok_active") else None
        )
        sc_reports["tiktok_inactive"] = (
            read_any(files["tiktok_inactive"].getvalue(), files["tiktok_inactive"].name)
            if files.get("tiktok_inactive") else None
        )

    analyzation_df = apply_statuses(country, base, sc_reports)
    input_df = build_input_sheet(country, analyzation_df, content_df, ecom_df)
    analyzation_df = push_final_status_back(country, analyzation_df, input_df)

    return write_output_workbook(country, analyzation_df, input_df)


# --------------------------------------------------------------------------
# Streamlit UI
# --------------------------------------------------------------------------

st.set_page_config(page_title="Input Analyzation", layout="wide")

st.markdown(
    """
    <style>
    .main-title {font-size: 2.2rem; font-weight: 700; margin-bottom: 0.2rem;}
    .section-header {font-size: 1.15rem; font-weight: 600; margin-top: 1.2rem; margin-bottom: 0.3rem;}
    .uploaded-name {color: #1F4E78; font-size: 0.85rem; margin-top: -0.4rem;}
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown('<div class="main-title">Input Analyzation</div>', unsafe_allow_html=True)

st.markdown('<div class="section-header">Select Country</div>', unsafe_allow_html=True)
country = st.selectbox("", ["SG", "MY", "PH"], label_visibility="collapsed")

files = {}

col1, col2 = st.columns(2)

with col1:
    st.markdown('<div class="section-header">Content File</div>', unsafe_allow_html=True)
    files["content"] = st.file_uploader("Content File", type=["csv", "xlsx", "xls"],
                                         key="content", label_visibility="collapsed")
    if files["content"]:
        st.markdown(f'<div class="uploaded-name">✅ {files["content"].name}</div>', unsafe_allow_html=True)

    st.markdown('<div class="section-header">Ecom Tracker</div>', unsafe_allow_html=True)
    files["ecom"] = st.file_uploader("Ecom Tracker", type=["csv", "xlsx", "xls"],
                                      key="ecom", label_visibility="collapsed")
    if files["ecom"]:
        st.markdown(f'<div class="uploaded-name">✅ {files["ecom"].name}</div>', unsafe_allow_html=True)

    st.markdown('<div class="section-header">Inventory File</div>', unsafe_allow_html=True)
    files["inventory"] = st.file_uploader("Inventory File", type=["csv", "xlsx", "xls"],
                                           key="inventory", label_visibility="collapsed")
    if files["inventory"]:
        st.markdown(f'<div class="uploaded-name">✅ {files["inventory"].name}</div>', unsafe_allow_html=True)

    st.markdown('<div class="section-header">Lazada SC</div>', unsafe_allow_html=True)
    files["lazada"] = st.file_uploader("Lazada SC", type=["csv", "xlsx", "xls"],
                                        key="lazada", label_visibility="collapsed")
    if files["lazada"]:
        st.markdown(f'<div class="uploaded-name">✅ {files["lazada"].name}</div>', unsafe_allow_html=True)

with col2:
    st.markdown('<div class="section-header">Shopee SC</div>', unsafe_allow_html=True)
    files["shopee"] = st.file_uploader("Shopee SC (xlsx/csv, or ZIP of Mass Update sheets)",
                                        type=["csv", "xlsx", "xls", "zip"],
                                        key="shopee", label_visibility="collapsed")
    if files["shopee"]:
        st.markdown(f'<div class="uploaded-name">✅ {files["shopee"].name}</div>', unsafe_allow_html=True)

    st.markdown('<div class="section-header">Zalora SC</div>', unsafe_allow_html=True)
    files["zalora"] = st.file_uploader("Zalora SC", type=["csv", "xlsx", "xls"],
                                        key="zalora", label_visibility="collapsed")
    if files["zalora"]:
        st.markdown(f'<div class="uploaded-name">✅ {files["zalora"].name}</div>', unsafe_allow_html=True)

    if country == "MY":
        st.markdown('<div class="section-header">TikTok SC</div>', unsafe_allow_html=True)
        tiktok_mode = st.selectbox("TikTok Status", ["Active", "Inactive"], key="tiktok_mode",
                                    label_visibility="collapsed")
        files["tiktok_active"] = st.file_uploader("TikTok Active SC Report", type=["csv", "xlsx", "xls"],
                                                    key="tiktok_active")
        if files["tiktok_active"]:
            st.markdown(f'<div class="uploaded-name">✅ {files["tiktok_active"].name}</div>', unsafe_allow_html=True)

        files["tiktok_inactive"] = st.file_uploader("TikTok Inactive SC Report", type=["csv", "xlsx", "xls"],
                                                      key="tiktok_inactive")
        if files["tiktok_inactive"]:
            st.markdown(f'<div class="uploaded-name">✅ {files["tiktok_inactive"].name}</div>', unsafe_allow_html=True)

# --------------------------------------------------------------------------
# Mandatory-file validation & Generate Output
# --------------------------------------------------------------------------

required_keys = ["content", "ecom", "inventory", "lazada", "shopee", "zalora"]
if country == "MY":
    required_keys += ["tiktok_active", "tiktok_inactive"]

all_uploaded = all(files.get(k) is not None for k in required_keys)

st.markdown('<div class="section-header">Generate Output</div>', unsafe_allow_html=True)

generate = st.button("Generate Output", disabled=not all_uploaded, type="primary")

if not all_uploaded:
    st.caption("Upload all required files to enable Generate Output.")

if generate:
    try:
        with st.spinner("Processing files and building the Input Analyzation workbook..."):
            output_bytes = run_pipeline(country, files)
        st.success("Output generated successfully.")
        st.download_button(
            label="Download Input Analyzation.xlsx",
            data=output_bytes,
            file_name=f"Input_Analyzation_{country}_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        st.error(f"Failed to generate output: {e}")
