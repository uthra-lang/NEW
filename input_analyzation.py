"""
Input Analyzation - Processing Script
Supports SG, MY, PH countries
Usage: python input_analyzation.py --country MY --content ... --ecom ... --inventory ...
       --lazada ... --shopee-zip ... --zalora ... [--tiktok-active ...] [--tiktok-inactive ...] [--output ...]
"""

import pandas as pd
import numpy as np
import zipfile
import os
import io
import subprocess
import tempfile
import shutil
from datetime import datetime, date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# ── Constants ──────────────────────────────────────────────────────────────
PAST_LAUNCH_YEARS = {2017, 2018, 2019, 2020, 2021, 2022, 2023, 2024, 2025}

DUAL_SIZES = {
    "S/M", "L/XL", "M/L", "XXS/S", "XS/S", "S/S", "M/S", "L/S", "XL/S",
    "XXL/S", "XXS/L", "XS/L", "S/L", "L/L", "XL/L", "XXL/L",
}

INVALID_SIZE_PATTERNS = ["12-2", "1-12", "10-11", "9-11.5", "12-1.5", "9-1.5"]

TODAY = datetime.today()
_next_month = TODAY.month % 12 + 1
_next_year = TODAY.year if TODAY.month < 12 else TODAY.year + 1
END_OF_CURRENT_MONTH = pd.Timestamp(datetime(_next_year, _next_month, 1)) - pd.Timedelta(days=1)


# ── Helpers ────────────────────────────────────────────────────────────────

def to_ts(val):
    if pd.isna(val) or val == "" or val is None:
        return pd.NaT
    if isinstance(val, (datetime, date, pd.Timestamp)):
        return pd.Timestamp(val)
    if isinstance(val, (int, float)):
        try:
            return pd.Timestamp("1899-12-30") + pd.Timedelta(days=int(val))
        except Exception:
            return pd.NaT
    try:
        return pd.Timestamp(str(val))
    except Exception:
        return pd.NaT


def insert_underscore(val):
    """Insert underscore before last 2 digits: 12345678 → 123456_78"""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s[:-2] + "_" + s[-2:] if len(s) > 2 else s


def ean_str(val):
    if pd.isna(val) or val == "":
        return ""
    s = str(val).strip()
    return s[:-2] if s.endswith(".0") else s


def read_excel_safe(path_or_bytes, dtype=str, **kwargs):
    """Read Excel with fallback for openpyxl compatibility issues."""
    try:
        return pd.read_excel(path_or_bytes, dtype=dtype, **kwargs)
    except Exception:
        # Fallback: use extract-text via subprocess
        if isinstance(path_or_bytes, (str, os.PathLike)):
            result = subprocess.run(
                ["extract-text", str(path_or_bytes)],
                capture_output=True, text=True
            )
            lines = [ln for ln in result.stdout.split("\n") if not ln.startswith("##") and ln.strip()]
            if not lines:
                return pd.DataFrame()
            from io import StringIO
            return pd.read_csv(StringIO("\n".join(lines)), sep="\t", dtype=str, **{k: v for k, v in kwargs.items() if k in ("header",)})
        return pd.DataFrame()


def read_excel_from_zip_member(z, name):
    """Read xlsx from inside ZipFile, handling openpyxl issues via temp file."""
    with z.open(name) as f:
        data = f.read()
    # Write to temp file and use extract-text (most reliable)
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        tmp.write(data)
        tmp_path = tmp.name
    try:
        result = subprocess.run(["extract-text", tmp_path], capture_output=True, text=True)
        lines = [ln for ln in result.stdout.split("\n") if not ln.startswith("##") and ln.strip()]
        if not lines:
            return pd.DataFrame()
        from io import StringIO
        df = pd.read_csv(StringIO("\n".join(lines)), sep="\t", dtype=str, on_bad_lines="skip")
        return df
    finally:
        os.unlink(tmp_path)


def style_header(ws, row, cols, fill_hex="2E3A59"):
    fill = PatternFill("solid", fgColor=fill_hex)
    font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for c in range(1, cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill
        cell.font = font
        cell.alignment = align


def style_data_row(ws, row, cols, alt=False):
    fill = PatternFill("solid", fgColor="F2F4F8" if alt else "FFFFFF")
    font = Font(name="Arial", size=9)
    for c in range(1, cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(vertical="center")


def auto_width(ws):
    for col in ws.columns:
        max_len = max((len(str(cell.value)) for cell in col if cell.value), default=8)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 2, 40)


# ── Loaders ────────────────────────────────────────────────────────────────

def load_content_file(path):
    df = read_excel_safe(path, dtype=str)
    df.columns = df.columns.str.strip()
    return df


def load_ecom_tracker_smart(path, country):
    xl = pd.ExcelFile(path)
    sheet = country if country in xl.sheet_names else xl.sheet_names[0]

    raw = pd.read_excel(path, sheet_name=sheet, header=None, dtype=str)
    header_row = None
    for i, row in raw.iterrows():
        vals = [str(v).strip() for v in row.values]
        if any(v in ("Style#", "PIM Article#", "Syle#", "PIM Style") for v in vals):
            header_row = i
            break
    header_row = header_row if header_row is not None else 2

    raw.columns = [str(v).strip() for v in raw.iloc[header_row].values]
    df = raw.iloc[header_row + 1:].reset_index(drop=True)
    df = df.dropna(how="all")
    return df


def load_lazada_sc(path):
    df = read_excel_safe(path, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    # Keep only rows where Product ID is a long number
    data = df[df.iloc[:, 0].apply(lambda x: str(x).strip().isdigit() and len(str(x).strip()) > 5)]
    return data


def _shopee_block_to_eanpid(df):
    """Given a raw block of Shopee mass-update rows (one source file's worth),
    locate the internal header row, rename columns, and derive _EAN/_ProductID."""
    header_found = False
    for i, row in df.iterrows():
        vals = [str(v).strip() for v in row.values]
        if "Product ID" in vals:
            df.columns = [str(v).strip() for v in row.values]
            df = df.iloc[i + 1:].reset_index(drop=True)
            header_found = True
            break
    if not header_found:
        return None

    col_map = {}
    for c in df.columns:
        cl = str(c).lower().strip()
        if cl in ("et_title_product_id", "product id"):
            col_map[c] = "_ProductID"
        elif cl in ("et_title_parent_sku", "parent sku"):
            col_map[c] = "_ParentSKU"
        elif cl in ("et_title_variation_sku", "sku"):
            col_map[c] = "_SKU"

    df = df.rename(columns=col_map)

    if "_SKU" in df.columns and "_ParentSKU" in df.columns:
        df["_EAN"] = df.apply(
            lambda r: ean_str(r["_SKU"]) if ean_str(r["_SKU"]) else ean_str(r["_ParentSKU"]), axis=1
        )
    elif "_SKU" in df.columns:
        df["_EAN"] = df["_SKU"].apply(ean_str)
    elif "_ParentSKU" in df.columns:
        df["_EAN"] = df["_ParentSKU"].apply(ean_str)
    else:
        df["_EAN"] = ""

    if "_ProductID" not in df.columns:
        df["_ProductID"] = ""

    return df[["_EAN", "_ProductID"]]


def load_shopee_zip(zip_path):
    """Extract all xlsx from ZIP, merge into one DataFrame with _EAN and _ProductID."""
    frames = []
    with zipfile.ZipFile(zip_path, "r") as z:
        for name in z.namelist():
            if not name.endswith(".xlsx"):
                continue
            try:
                df = read_excel_from_zip_member(z, name)
                if df.empty:
                    continue
                df.columns = [str(c).strip() for c in df.columns]
                result = _shopee_block_to_eanpid(df)
                if result is not None:
                    frames.append(result)
            except Exception as e:
                print(f"  Warning: could not read {name}: {e}")

    if not frames:
        return pd.DataFrame(columns=["_EAN", "_ProductID"])
    return pd.concat(frames, ignore_index=True)


def load_shopee_consolidated(path):
    """Read a single consolidated Shopee export (xlsx or csv) where multiple
    source files have been stacked on top of each other, identified by a
    leading 'Source.Name' (or similar) column. Each block still carries its
    own embedded header row (containing 'Product ID')."""
    ext = os.path.splitext(str(path))[1].lower()
    if ext == ".csv":
        raw = pd.read_csv(path, dtype=str, header=None)
    else:
        raw = pd.read_excel(path, dtype=str, header=None)
    raw.columns = range(raw.shape[1])

    group_col = raw.iloc[:, 0]
    blocks = []
    current_val = object()
    start_idx = 0
    for i, v in enumerate(group_col):
        if v != current_val:
            if i != 0:
                blocks.append((start_idx, i))
            current_val = v
            start_idx = i
    blocks.append((start_idx, len(group_col)))

    frames = []
    for s, e in blocks:
        block = raw.iloc[s:e].reset_index(drop=True)
        try:
            result = _shopee_block_to_eanpid(block)
            if result is not None:
                frames.append(result)
        except Exception as ex:
            print(f"  Warning: could not parse Shopee block rows {s}-{e}: {ex}")

    if not frames:
        return pd.DataFrame(columns=["_EAN", "_ProductID"])
    return pd.concat(frames, ignore_index=True)


def load_shopee(path):
    """Dispatch Shopee SC loading based on file type: .zip (mass-update zip of
    per-store xlsx files) or a single consolidated .xlsx/.csv export."""
    ext = os.path.splitext(str(path))[1].lower()
    if ext == ".zip":
        return load_shopee_zip(path)
    return load_shopee_consolidated(path)


def load_zalora_sc(path):
    df = read_excel_safe(path, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def load_tiktok_sc(active_path, inactive_path):
    frames = []
    for fpath in [active_path, inactive_path]:
        if not fpath or not os.path.exists(fpath):
            continue
        df = read_excel_safe(fpath, dtype=str)
        df.columns = [str(c).strip() for c in df.columns]
        for i, row in df.iterrows():
            vals = [str(v).strip() for v in row.values]
            if "Product ID" in vals:
                df.columns = [str(v).strip() for v in row.values]
                df = df.iloc[i + 1:].reset_index(drop=True)
                break
        # TikTok uses product_id and seller_sku cols
        pid_col = next((c for c in df.columns if c.lower() in ("product id", "product_id")), None)
        sku_col = next((c for c in df.columns if "seller" in c.lower() and "sku" in c.lower()), None)
        df["_EAN"] = df[sku_col].apply(ean_str) if sku_col else ""
        df["_ProductID"] = df[pid_col].apply(lambda x: str(x).strip()) if pid_col else ""
        frames.append(df[["_EAN", "_ProductID"]])

    if not frames:
        return pd.DataFrame(columns=["_EAN", "_ProductID"])
    return pd.concat(frames, ignore_index=True)


def load_inventory(path):
    ext = os.path.splitext(str(path))[1].lower()
    if ext == ".csv":
        df = pd.read_csv(path, dtype=str)
    else:
        df = read_excel_safe(path, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    return df


# ── Lookup builders ────────────────────────────────────────────────────────

def build_lazada_lookup(df):
    pid_col = next((c for c in df.columns if c.lower().replace(" ", "") in ("productid", "product id")), None)
    ean_col = next((c for c in df.columns if c.lower() in ("sellersku", "seller sku")), None)
    if not pid_col or not ean_col:
        return {}
    lookup = {}
    for _, row in df.iterrows():
        e = ean_str(row[ean_col])
        p = str(row[pid_col]).strip()
        if e and p and p not in ("", "nan"):
            lookup[e] = p
    return lookup


def build_shopee_lookup(df):
    if "_EAN" not in df.columns:
        return {}
    lookup = {}
    for _, row in df.iterrows():
        e = ean_str(row.get("_EAN", ""))
        p = str(row.get("_ProductID", "")).strip()
        if e and p and p not in ("", "nan"):
            lookup[e] = p
    return lookup


def build_zalora_lookup(df):
    ean_col = next((c for c in df.columns if c.lower() in ("sellersku", "seller sku")), None)
    sku_col = next((c for c in df.columns if c.lower() == "shopsku"), None)
    if not ean_col or not sku_col:
        return {}
    lookup = {}
    for _, row in df.iterrows():
        e = ean_str(row[ean_col])
        s = str(row[sku_col]).strip() if not pd.isna(row[sku_col]) else ""
        if e:
            lookup[e] = s if s not in ("nan",) else ""
    return lookup


def build_tiktok_lookup(df):
    if "_EAN" not in df.columns:
        return {}
    lookup = {}
    for _, row in df.iterrows():
        e = ean_str(row.get("_EAN", ""))
        p = str(row.get("_ProductID", "")).strip()
        if e and p and p not in ("", "nan"):
            lookup[e] = p
    return lookup


# ── Quantity ───────────────────────────────────────────────────────────────

def calc_qty_ph(inv_df, content_df):
    avail_col = next((c for c in inv_df.columns if "avail" in c.lower() and "qty" in c.lower()), None)
    ean_inv = next((c for c in inv_df.columns if c.lower() == "ean"), None)
    color_col = next((c for c in content_df.columns if "color" in c.lower() and "no" in c.lower()), content_df.columns[0])
    ean_col = next((c for c in content_df.columns if c.lower() == "ean"), content_df.columns[1])

    if not avail_col or not ean_inv:
        return {}

    ean_to_color = {}
    for _, r in content_df.iterrows():
        e = ean_str(r.get(ean_col, ""))
        if e:
            ean_to_color[e] = str(r.get(color_col, "")).strip()

    color_qty = {}
    for _, r in inv_df.iterrows():
        e = ean_str(r[ean_inv])
        color = ean_to_color.get(e)
        if color:
            try:
                color_qty[color] = color_qty.get(color, 0) + float(str(r[avail_col]).strip() or 0)
            except ValueError:
                pass

    result = {}
    for _, r in content_df.iterrows():
        e = ean_str(r.get(ean_col, ""))
        c = str(r.get(color_col, "")).strip()
        result[e] = int(color_qty.get(c, 0))
    return result


def calc_qty_style(inv_df, style_col_name, qty_col_name):
    """Group by style-key (with _ inserted), sum qty. Returns {style_key: qty}."""
    style_col = next((c for c in inv_df.columns if c.lower() == style_col_name.lower()), None)
    qty_col = next((c for c in inv_df.columns if c.lower().replace(" ", "") == qty_col_name.lower().replace(" ", "")), None)
    if not style_col or not qty_col:
        return {}
    result = {}
    for _, r in inv_df.iterrows():
        raw = str(r[style_col]).strip()
        if raw.endswith(".0"):
            raw = raw[:-2]
        key = insert_underscore(raw)
        try:
            result[key] = result.get(key, 0) + float(str(r[qty_col]).strip() or 0)
        except ValueError:
            pass
    return result


# ── Status Logic ───────────────────────────────────────────────────────────

def lazada_status(ean, mp_val, launch_ts, qty, laz_lookup):
    pid = laz_lookup.get(ean, "")
    if pid:
        return pid
    cur = str(mp_val).strip().upper()
    if cur in ("NO", "OFF"):
        return pid if pid else cur
    if pd.notna(launch_ts) and launch_ts > END_OF_CURRENT_MONTH:
        return "Future Launch"
    if pd.notna(launch_ts) and launch_ts.year in PAST_LAUNCH_YEARS and int(qty or 0) == 0:
        return "No Stock Listing"
    return "To List"


def shopee_status(ean, mp_val, launch_ts, qty, shop_lookup):
    pid = shop_lookup.get(ean, "")
    if pid:
        return pid
    cur = str(mp_val).strip().upper()
    if cur in ("NO", "OFF"):
        return pid if pid else cur
    if pd.notna(launch_ts) and launch_ts > END_OF_CURRENT_MONTH:
        return "Future Launch"
    if pd.notna(launch_ts) and launch_ts.year in PAST_LAUNCH_YEARS and int(qty or 0) == 0:
        return "No Stock Listing"
    return "To List"


def zalora_status(ean, mp_val, launch_ts, qty, zal_lookup):
    shopsku = zal_lookup.get(ean, None)
    if shopsku is not None and shopsku != "":
        return shopsku
    cur = str(mp_val).strip().upper()
    if cur in ("NO", "OFF"):
        if shopsku is not None and shopsku != "":
            return shopsku
        if shopsku == "":
            return "QC Pending/Rejection"
        return cur
    if pd.notna(launch_ts) and launch_ts > END_OF_CURRENT_MONTH:
        return "Future Launch"
    if pd.notna(launch_ts) and launch_ts.year in PAST_LAUNCH_YEARS and int(qty or 0) == 0:
        return "No Stock Listing"
    return "To List"


def tiktok_status(ean, mp_val, launch_ts, qty, tik_lookup):
    pid = tik_lookup.get(ean, "")
    if pid:
        return pid
    cur = str(mp_val).strip().upper()
    if cur in ("NO", "OFF"):
        return pid if pid else cur
    if pd.notna(launch_ts) and launch_ts > END_OF_CURRENT_MONTH:
        return "Future Launch"
    if pd.notna(launch_ts) and launch_ts.year in PAST_LAUNCH_YEARS and int(qty or 0) == 0:
        return "No Stock Listing"
    return "To List"


# ── Missing Details ────────────────────────────────────────────────────────

def find_col(cols, *keywords):
    """Find column matching all keywords (case-insensitive)."""
    kw = [k.lower() for k in keywords]
    for c in cols:
        cl = str(c).lower()
        if all(k in cl for k in kw):
            return c
    return None


def missing_details(content_row, country, ecom_index, ec_style_col, color_col):
    issues = []
    cols = content_row.index.tolist()

    title_col = find_col(cols, "regional display name", "english") or find_col(cols, "display name")
    if title_col:
        v = str(content_row.get(title_col, "")).strip()
        if not v or v in ("nan", ""):
            issues.append("Missing : Title")

    desc_col = find_col(cols, "long description", "english") or find_col(cols, "long description")
    if desc_col:
        v = str(content_row.get(desc_col, "")).strip()
        if not v or v in ("nan", ""):
            issues.append("Missing : Long Desc")

    size_col = find_col(cols, "print size code", "uk") or find_col(cols, "size code")
    if size_col:
        sz = str(content_row.get(size_col, "")).strip()
        if sz in ("", "-", "nan"):
            issues.append("Missing : Size")

    # RRP check
    color_no = str(content_row.get(color_col, "")).strip()
    ec_row = ecom_index.get(color_no)
    if ec_row is not None:
        if country == "PH":
            rrp_col = find_col(list(ec_row.index), "ph ec rrp") or find_col(list(ec_row.index), "ph", "rrp")
        elif country == "MY":
            rrp_col = find_col(list(ec_row.index), "my rrp")
        else:
            rrp_col = find_col(list(ec_row.index), "sg rrp") or find_col(list(ec_row.index), "bau", "rrp")

        if rrp_col:
            rrp_val = str(ec_row.get(rrp_col, "")).strip()
            if rrp_val in ("", "nan", "0", "0.0"):
                issues.append("Missing : RRP")
        else:
            issues.append("Missing : RRP")

    return ", ".join(issues)


def dual_size_check(content_row):
    cols = content_row.index.tolist()
    div_col = find_col(cols, "div") or find_col(cols, "product division")
    size_col = find_col(cols, "print size code", "uk") or find_col(cols, "size code")
    if div_col and size_col:
        if str(content_row.get(div_col, "")).strip().upper() == "APP":
            sz = str(content_row.get(size_col, "")).strip()
            if sz in DUAL_SIZES:
                return "Skipped : Dual Size"
    return ""


def invalid_size_check(content_row):
    cols = content_row.index.tolist()
    size_col = find_col(cols, "print size code", "uk") or find_col(cols, "size code")
    if size_col:
        sz = str(content_row.get(size_col, "")).strip()
        for pat in INVALID_SIZE_PATTERNS:
            if pat in sz:
                return "To List, Skipped : Invalid Size"
    return ""


def final_input_status(missing, dual, invalid):
    if missing:
        return missing
    if dual:
        return dual
    if invalid:
        return invalid
    return "To List"


# ── Main Process ───────────────────────────────────────────────────────────

def ec_col_find(df, *candidates):
    for name in candidates:
        for c in df.columns:
            if c.strip().lower() == name.lower():
                return c
        for c in df.columns:
            if name.lower() in c.strip().lower():
                return c
    return None


def process(country, content_path, ecom_path, inventory_path,
            lazada_path, shopee_zip_path, zalora_path,
            tiktok_active_path=None, tiktok_inactive_path=None,
            output_path="Input_Analyzation_Output.xlsx"):

    print(f"\n{'='*60}")
    print(f"Processing: {country}")
    print(f"{'='*60}")

    print("Loading files...")
    content_df = load_content_file(content_path)
    ecom_df = load_ecom_tracker_smart(ecom_path, country)
    inv_df = load_inventory(inventory_path)
    laz_df = load_lazada_sc(lazada_path)
    shopee_df = load_shopee(shopee_zip_path)
    zal_df = load_zalora_sc(zalora_path)

    laz_lookup = build_lazada_lookup(laz_df)
    shop_lookup = build_shopee_lookup(shopee_df)
    zal_lookup = build_zalora_lookup(zal_df)
    tik_lookup = {}
    if country == "MY":
        tik_df = load_tiktok_sc(tiktok_active_path, tiktok_inactive_path)
        tik_lookup = build_tiktok_lookup(tik_df)

    print(f"  Lazada listings found: {len(laz_lookup)}")
    print(f"  Shopee listings found: {len(shop_lookup)}")
    print(f"  Zalora listings found: {len(zal_lookup)}")
    if country == "MY":
        print(f"  TikTok listings found: {len(tik_lookup)}")

    # Key columns
    color_col = (find_col(list(content_df.columns), "color no") or
                 find_col(list(content_df.columns), "color", "no") or
                 content_df.columns[0])
    ean_col = find_col(list(content_df.columns), "ean") or content_df.columns[1]

    # Quantity
    print("Calculating quantities...")
    if country == "PH":
        qty_ean = calc_qty_ph(inv_df, content_df)
    elif country == "MY":
        qty_style = calc_qty_style(inv_df, "Style", "QtyAvailable")
    elif country == "SG":
        qty_style = calc_qty_style(inv_df, "RETAIL_PROD", "QTY")

    def get_qty(content_row):
        ean = ean_str(content_row.get(ean_col, ""))
        if country == "PH":
            return qty_ean.get(ean, 0)
        color_no = str(content_row.get(color_col, "")).strip()
        raw = color_no.replace(" ", "")
        if raw.endswith(".0"):
            raw = raw[:-2]
        key = insert_underscore(raw)
        return int(qty_style.get(color_no, qty_style.get(key, 0)))

    # Ecom column detection
    if country == "PH":
        ec_key_col = ec_col_find(ecom_df, "PIM Article#", "Article#")
        content_match_col = ec_col_find(content_df, "PIM Article#", "Article#") or color_col
        ec_launch = ec_col_find(ecom_df, "Launch Dates", "LAUNCH DATES")
        ec_laz = ec_col_find(ecom_df, "LAZADA")
        ec_shop = ec_col_find(ecom_df, "SHOPEE")
        ec_zal = ec_col_find(ecom_df, "ZALORA")
    elif country == "SG":
        ec_key_col = ec_col_find(ecom_df, "Style#", "Syle#", "PIM Style")
        content_match_col = color_col
        ec_launch = ec_col_find(ecom_df, "Launch Dates", "LAUNCH DATES")
        ec_laz = ec_col_find(ecom_df, "LAZADA")
        ec_shop = ec_col_find(ecom_df, "SHOPEE")
        ec_zal = ec_col_find(ecom_df, "ZALORA")
    else:  # MY
        ec_key_col = ec_col_find(ecom_df, "Style#", "Syle#", "Style")
        content_match_col = color_col
        ec_sl_launch = ec_col_find(ecom_df, "Shopee & Lazada Launch Dates")
        ec_tz_launch = ec_col_find(ecom_df, "Tiktok & Zalora Launch Dates", "TikTok & Zalora")
        ec_laz = ec_col_find(ecom_df, "Lazada")
        ec_shop = ec_col_find(ecom_df, "Shopee")
        ec_zal = ec_col_find(ecom_df, "Zalora MP", "ZALORA")
        ec_tik = ec_col_find(ecom_df, "TIKTOK", "TikTok")

    # Build ecom index
    ecom_index = {}
    if ec_key_col:
        for _, row in ecom_df.iterrows():
            key = str(row[ec_key_col]).strip()
            if key and key not in ("", "nan"):
                ecom_index[key] = row

    print(f"  Ecom rows indexed: {len(ecom_index)}")

    # Build output rows
    print("Building output...")
    rows = []

    for _, cr in content_df.iterrows():
        color_no = str(cr.get(color_col, "")).strip()
        ean = ean_str(cr.get(ean_col, ""))
        qty = get_qty(cr)

        match_key = str(cr.get(content_match_col, "")).strip()
        ec_row = ecom_index.get(match_key)

        if country in ("SG", "PH"):
            launch_ts = to_ts(ec_row[ec_launch]) if ec_row is not None and ec_launch else pd.NaT
            laz_val = str(ec_row[ec_laz]).strip() if ec_row is not None and ec_laz else ""
            shop_val = str(ec_row[ec_shop]).strip() if ec_row is not None and ec_shop else ""
            zal_val = str(ec_row[ec_zal]).strip() if ec_row is not None and ec_zal else ""

            rows.append({
                "Color No": color_no,
                "EAN": ean,
                "Launch Date": launch_ts.strftime("%Y-%m-%d") if pd.notna(launch_ts) else "",
                "Lazada": laz_val,
                "Shopee": shop_val,
                "Zalora": zal_val,
                "Quantity": qty,
                "Lazada Status": lazada_status(ean, laz_val, launch_ts, qty, laz_lookup),
                "Shopee Status": shopee_status(ean, shop_val, launch_ts, qty, shop_lookup),
                "Zalora Status": zalora_status(ean, zal_val, launch_ts, qty, zal_lookup),
                "_cr": cr,
            })

        else:  # MY
            sl_ts = to_ts(ec_row[ec_sl_launch]) if ec_row is not None and ec_sl_launch else pd.NaT
            tz_ts = to_ts(ec_row[ec_tz_launch]) if ec_row is not None and ec_tz_launch else pd.NaT
            laz_val = str(ec_row[ec_laz]).strip() if ec_row is not None and ec_laz else ""
            shop_val = str(ec_row[ec_shop]).strip() if ec_row is not None and ec_shop else ""
            zal_val = str(ec_row[ec_zal]).strip() if ec_row is not None and ec_zal else ""
            tik_val = str(ec_row[ec_tik]).strip() if ec_row is not None and ec_tik else ""

            rows.append({
                "Color No": color_no,
                "EAN": ean,
                "Shopee & Lazada Launch Dates": sl_ts.strftime("%Y-%m-%d") if pd.notna(sl_ts) else "",
                "TikTok & Zalora Launch Dates": tz_ts.strftime("%Y-%m-%d") if pd.notna(tz_ts) else "",
                "Lazada": laz_val,
                "Shopee": shop_val,
                "Zalora": zal_val,
                "TikTok": tik_val,
                "Quantity": qty,
                "Lazada Status": lazada_status(ean, laz_val, sl_ts, qty, laz_lookup),
                "Shopee Status": shopee_status(ean, shop_val, sl_ts, qty, shop_lookup),
                "Zalora Status": zalora_status(ean, zal_val, tz_ts, qty, zal_lookup),
                "TikTok Status": tiktok_status(ean, tik_val, tz_ts, qty, tik_lookup),
                "_cr": cr,
            })

    print(f"  Total rows: {len(rows)}")

    # ── Write Excel ──
    wb = Workbook()

    # Sheet 1: Input Analyzation
    ws_ia = wb.active
    ws_ia.title = "Input Analyzation"

    if country in ("SG", "PH"):
        ia_headers = ["Color No", "EAN", "Launch Date",
                      "Lazada", "Shopee", "Zalora",
                      "Quantity", "Lazada Status", "Shopee Status", "Zalora Status"]
        status_cols = ["Lazada Status", "Shopee Status", "Zalora Status"]
    else:
        ia_headers = ["Color No", "EAN",
                      "Shopee & Lazada Launch Dates", "TikTok & Zalora Launch Dates",
                      "Lazada", "Shopee", "Zalora", "TikTok",
                      "Quantity",
                      "Lazada Status", "Shopee Status", "Zalora Status", "TikTok Status"]
        status_cols = ["Lazada Status", "Shopee Status", "Zalora Status", "TikTok Status"]

    for c, h in enumerate(ia_headers, 1):
        ws_ia.cell(row=1, column=c, value=h)
    style_header(ws_ia, 1, len(ia_headers))
    ws_ia.row_dimensions[1].height = 28

    for r_idx, rd in enumerate(rows, 2):
        for c_idx, h in enumerate(ia_headers, 1):
            ws_ia.cell(row=r_idx, column=c_idx, value=rd.get(h, ""))
        style_data_row(ws_ia, r_idx, len(ia_headers), alt=(r_idx % 2 == 0))

    ws_ia.freeze_panes = "A2"
    auto_width(ws_ia)

    # Sheet 2: Input (To List EANs)
    ws_input = wb.create_sheet("Input")

    to_list_eans = set()
    for rd in rows:
        for sc in status_cols:
            if rd.get(sc) == "To List":
                to_list_eans.add(rd["EAN"])

    seen = set()
    unique_tl = []
    for rd in rows:
        if rd["EAN"] in to_list_eans and rd["EAN"] not in seen:
            seen.add(rd["EAN"])
            unique_tl.append(rd)

    content_headers = list(content_df.columns)
    input_headers = content_headers + ["Missing Details", "Final Input Status"]

    for c_idx, h in enumerate(input_headers, 1):
        ws_input.cell(row=1, column=c_idx, value=h)
    style_header(ws_input, 1, len(input_headers))
    ws_input.row_dimensions[1].height = 28

    final_status_map = {}
    for r_idx, rd in enumerate(unique_tl, 2):
        cr = rd["_cr"]
        for c_idx, h in enumerate(content_headers, 1):
            v = cr.get(h, "")
            ws_input.cell(row=r_idx, column=c_idx, value="" if pd.isna(v) else str(v))

        missing = missing_details(cr, country, ecom_index, ec_key_col, color_col)
        dual = dual_size_check(cr)
        inv_sz = invalid_size_check(cr)
        final = final_input_status(missing, dual, inv_sz)

        ws_input.cell(row=r_idx, column=len(content_headers) + 1, value=missing)
        ws_input.cell(row=r_idx, column=len(content_headers) + 2, value=final)
        style_data_row(ws_input, r_idx, len(input_headers), alt=(r_idx % 2 == 0))
        final_status_map[rd["EAN"]] = final

    ws_input.freeze_panes = "A2"
    auto_width(ws_input)

    # Update Input Analyzation: replace "To List" with final status
    status_idx = {h: i for i, h in enumerate(ia_headers, 1) if "Status" in h}
    ean_idx = ia_headers.index("EAN") + 1

    for r_idx in range(2, len(rows) + 2):
        ean = ws_ia.cell(row=r_idx, column=ean_idx).value
        if ean in final_status_map:
            final = final_status_map[ean]
            for sc, ci in status_idx.items():
                cell = ws_ia.cell(row=r_idx, column=ci)
                if cell.value == "To List":
                    cell.value = final

    wb.save(output_path)
    print(f"\n✓ Output saved: {output_path}")
    print(f"  Input Analyzation: {len(rows)} rows")
    print(f"  Input (To List):   {len(unique_tl)} rows")
    return output_path


# ── CLI ────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Input Analyzation Processor")
    parser.add_argument("--country", required=True, choices=["SG", "MY", "PH"])
    parser.add_argument("--content", required=True)
    parser.add_argument("--ecom", required=True)
    parser.add_argument("--inventory", required=True)
    parser.add_argument("--lazada", required=True)
    parser.add_argument("--shopee-zip", required=True)
    parser.add_argument("--zalora", required=True)
    parser.add_argument("--tiktok-active", default=None)
    parser.add_argument("--tiktok-inactive", default=None)
    parser.add_argument("--output", default="Input_Analyzation_Output.xlsx")
    args = parser.parse_args()

    if args.country == "MY" and (not args.tiktok_active or not args.tiktok_inactive):
        parser.error("--tiktok-active and --tiktok-inactive are required for MY")

    process(
        country=args.country,
        content_path=args.content,
        ecom_path=args.ecom,
        inventory_path=args.inventory,
        lazada_path=args.lazada,
        shopee_zip_path=args.shopee_zip,
        zalora_path=args.zalora,
        tiktok_active_path=args.tiktok_active,
        tiktok_inactive_path=args.tiktok_inactive,
        output_path=args.output,
    )
