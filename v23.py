
# triune_app.py — Triune Takeoff (v23 • NSW-style UI + Sticky Run + Stable Mapping)
import io, re, json, hashlib
from datetime import datetime
from typing import Dict, List

import pandas as pd
import numpy as np
import streamlit as st
from zipfile import ZipFile
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

APP_TITLE = "Triune Takeoff — Style"
TRIUNE_COLUMNS = [
    "PRODUCT","BRAND","MODEL","QTY","TAG",
    "NECK SIZE","MODULE SIZE","DUCT SIZE","TYPE","MOUNTING",
    "ACCESSORIES1","ACCESSORIES2","REMARK"
]

# ----- Default style (editable from sidebar) -----
DEFAULT_COLORS = {
    "header": "#ECF3FA",   # Header + Grand Total
    "model":  "#F4B084",   # Model Total (except PRODUCT/BRAND)
    "product":"#92D050",   # Product Total
    "zebra":  "#F7F7F7",   # Zebra stripe
    "qtygold":"#FFF2CC"    # QTY detail rows
}
BOLD_COLUMNS_DEFAULT = "PRODUCT,BRAND,TAG,MODULE SIZE,TYPE,ACCESSORIES1"

# Strict grouping keys (do not merge if any differ)
STRICT_KEYS = [
    "PRODUCT","BRAND","MODEL","TAG",
    "NECK SIZE","MODULE SIZE","DUCT SIZE","TYPE","MOUNTING"
]

# Customer → abbreviation mapping for filename
CUSTOMER_ABBR = {
    "Gustave Larson": "GAL",
    "Southvac Systems": "SS",
    "Midwest Mechanical Solutions": "MMS",
    "Haldeman": "HM",
    "Knape Associates": "KA",
    "Knape Dallas": "KAD",
    "Knape Houston": "KAH",
    "Applied Product Solutions": "APS",
}

# ---------------------------
# Robust upload reader (NSW-style)
# ---------------------------
def read_uploaded_file(uploaded_file):
    if uploaded_file is None:
        return None, "No file uploaded."
    name = uploaded_file.name.lower()
    # Excel first
    if name.endswith(('.xls', '.xlsx')):
        try:
            uploaded_file.seek(0)
            df = pd.read_excel(uploaded_file, dtype=str)
            if df.shape[1] == 0:
                return None, "Excel file read OK but no columns were detected."
            return df.fillna(''), None
        except Exception as e:
            return None, f"Failed to read Excel file: {e}"
    # Otherwise treat as CSV-like
    try:
        uploaded_file.seek(0)
        raw = uploaded_file.read()
        if isinstance(raw, bytes):
            try:
                text = raw.decode('utf-8-sig')
            except Exception:
                try:
                    text = raw.decode('latin1')
                except Exception:
                    return None, "Failed to decode CSV file bytes as UTF-8 or Latin-1."
        else:
            text = str(raw)
        lines = [ln for ln in text.splitlines() if ln.strip()!='']
        if not lines:
            return None, "CSV appears empty."
        sample = "\n".join(lines[:10])
        try:
            import csv as _csv
            dialect = _csv.Sniffer().sniff(sample)
            delim = dialect.delimiter
        except Exception:
            for d in [',',';','\t','|']:
                if d in sample: delim=d; break
            else: delim=','
        try:
            df = pd.read_csv(io.StringIO(text), sep=delim, dtype=str, engine='python')
        except Exception as e:
            try:
                df = pd.read_csv(io.StringIO(text), sep=None, engine='python', dtype=str)
            except Exception as e2:
                return None, f"Failed to parse CSV: {e} (fallback: {e2})"
        if df.shape[1] == 0:
            return None, "CSV read OK but no columns were detected."
        return df.fillna(''), None
    except Exception as e:
        return None, f"Unexpected failure reading file: {e}"

# ---------------------------
# Detection & helpers
# ---------------------------
def strip(x):
    if x is None or (isinstance(x,float) and pd.isna(x)): return ""
    return str(x).strip()

def detect_map(df: pd.DataFrame) -> Dict[str, str]:
    cols = {c.lower(): c for c in df.columns}
    def find(*names):
        for n in names:
            if n.lower() in cols: return cols[n.lower()]
        for key, orig in cols.items():
            for n in names:
                if n.lower() in key: return orig
        return ""
    return {
        "PRODUCT": find("subject","product","item","product name","prod"),
        "BRAND": find("manufacturer","brand","make","mfr"),
        "MODEL": find("model","catalog","cat no","catalog no"),
        "QTY": find("quantity","qty","count","qty.","q'ty"),
        "TAG": find("label","tag","ref","mark"),
        "NECK SIZE": find("neck size","neck"),
        "MODULE SIZE": find("module size","face size","module","face"),
        "DUCT SIZE": find("duct size","duct"),
        "TYPE": find("type","desc","description"),
        "MOUNTING": find("mounting","install"),
        "ACCESSORIES1": find("accessories","accessories1","accessory 1"),
        "ACCESSORIES2": find("accessories2","accessory 2"),
        "REMARK": find("remark","remarks","note","notes"),
        "UNIT": find("unit","units","zone","area")
    }

def neck_num(v):
    m = re.search(r"\d+(?:\.\d+)?", str(v))
    return float(m.group()) if m else np.inf

def _numbers_from_text(s: str):
    if s is None: return []
    s = str(s)
    s = re.sub(r"[×xX]", "x", s)
    s = re.sub(r"(?<=\d),(?=\d)", "", s)
    nums = re.findall(r"\d+(?:\.\d+)?", s)
    return [float(n) for n in nums]

def size_pair(s: str):
    nums = _numbers_from_text(s)
    if not nums: return (float("inf"), float("inf"))
    if len(nums)==1: return (nums[0], 0.0)
    return (nums[0], nums[1])

# ---------------------------
# Core Triune pipeline (strict + numeric sort)
# ---------------------------
def normalize(df: pd.DataFrame, mapping: Dict[str,str]):
    out = pd.DataFrame()
    for c in TRIUNE_COLUMNS:
        src = mapping.get(c,"")
        out[c] = df[src] if src in df.columns else ""
    out["QTY"] = pd.to_numeric(out["QTY"], errors="coerce").fillna(0)
    for c in out.columns:
        if c!="QTY": out[c] = out[c].map(strip)
    out["_NECK_NUM"] = out["NECK SIZE"].map(neck_num)
    mod = out["MODULE SIZE"].map(size_pair)
    dct = out["DUCT SIZE"].map(size_pair)
    out["_MODULE_W"] = [t[0] for t in mod]
    out["_MODULE_H"] = [t[1] for t in mod]
    out["_DUCT_W"]   = [t[0] for t in dct]
    out["_DUCT_H"]   = [t[1] for t in dct]
    unit_col = mapping.get("UNIT","")
    if unit_col and unit_col in df.columns:
        out["UNIT"] = df[unit_col].map(strip)
    return out, mapping

def apply_grouping_strict(df: pd.DataFrame) -> pd.DataFrame:
    grouped = (
        df.groupby(STRICT_KEYS, dropna=False)
          .agg({
              "QTY":"sum",
              "_NECK_NUM":"min","_MODULE_W":"min","_MODULE_H":"min","_DUCT_W":"min","_DUCT_H":"min",
              "ACCESSORIES1":"first","ACCESSORIES2":"first","REMARK":"first"
          }).reset_index()
    )
    grouped = grouped.sort_values(
        by=["PRODUCT","MODEL","TAG","_NECK_NUM","_MODULE_W","_MODULE_H","_DUCT_W","_DUCT_H","TYPE","MOUNTING","BRAND"]
    ).reset_index(drop=True)
    return grouped

def build_rows_toprow(df: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for p, Gp in df.groupby("PRODUCT", dropna=False):
        for (prod, brand, model), g in Gp.groupby(["PRODUCT","BRAND","MODEL"], dropna=False):
            first=True
            for _, r in g.iterrows():
                rec = {c: r.get(c,"") for c in TRIUNE_COLUMNS}
                if not first: rec.update({"PRODUCT":"","BRAND":"","MODEL":""})
                first=False
                rows.append(rec)
            rows.append({**{c:"" for c in TRIUNE_COLUMNS}, "MODEL": f"{model} Total", "QTY": float(g["QTY"].sum())})
        rows.append({**{c:"" for c in TRIUNE_COLUMNS}, "PRODUCT": f"{p} Total", "QTY": float(Gp["QTY"].sum())})
    rows.append({**{c:"" for c in TRIUNE_COLUMNS}, "PRODUCT": "Grand Total", "QTY": float(df["QTY"].sum())})
    return pd.DataFrame(rows)[TRIUNE_COLUMNS]

def style_to_excel_bytes(df: pd.DataFrame,
                         header_hex, model_hex, product_hex, zebra_hex, qty_gold_hex,
                         bold_cols: List[str]) -> bytes:
    def hex_to_fg(h): return h.replace("#","").upper()

    wb = Workbook()
    ws = wb.active
    ws.title = "Triune Output"
    ws.freeze_panes = "A2"

    # header
    ws.append(TRIUNE_COLUMNS)
    for row in df.itertuples(index=False, name=None):
        ws.append(list(row))

    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor=hex_to_fg(header_hex))
    model_fill  = PatternFill("solid", fgColor=hex_to_fg(model_hex))
    product_fill= PatternFill("solid", fgColor=hex_to_fg(product_hex))
    zebra_fill  = PatternFill("solid", fgColor=hex_to_fg(zebra_hex))
    qty_fill    = PatternFill("solid", fgColor=hex_to_fg(qty_gold_hex))

    qty_idx = TRIUNE_COLUMNS.index("QTY")+1
    prod_idx= 1
    brand_idx=2
    model_idx=3

    # header style
    for c in range(1, len(TRIUNE_COLUMNS)+1):
        cell = ws.cell(1, c)
        cell.fill = header_fill
        cell.font = Font(bold=True, color="000000")
        cell.border = border
        cell.alignment = Alignment(horizontal="left", vertical="center")

    # rows
    for r in range(2, ws.max_row+1):
        v_prod = (ws.cell(r, prod_idx).value or "")
        v_mod  = (ws.cell(r, model_idx).value or "")
        is_pt = v_prod.endswith(" Total") and v_prod != "Grand Total"
        is_gt = v_prod == "Grand Total"
        is_mt = v_mod.endswith(" Total")

        # base
        for c in range(1, len(TRIUNE_COLUMNS)+1):
            col_name = TRIUNE_COLUMNS[c-1]
            cell = ws.cell(r, c)
            cell.border = border
            cell.font = Font(bold=(col_name in set(bold_cols)), color="000000")
            cell.alignment = Alignment(horizontal="left", vertical="center")
            if c == qty_idx:
                cell.number_format = '#,##0'

        if is_mt:
            for c in range(1, len(TRIUNE_COLUMNS)+1):
                if c in (prod_idx, brand_idx): continue
                ws.cell(r, c).fill = model_fill
                ws.cell(r, c).font = Font(bold=True, color="000000")
        elif is_pt:
            for c in range(1, len(TRIUNE_COLUMNS)+1):
                ws.cell(r, c).fill = product_fill
                ws.cell(r, c).font = Font(bold=True, color="000000")
        elif is_gt:
            for c in range(1, len(TRIUNE_COLUMNS)+1):
                ws.cell(r, c).fill = header_fill
                ws.cell(r, c).font = Font(bold=True, color="000000")
        else:
            if r % 2 == 0:
                for c in range(1, len(TRIUNE_COLUMNS)+1):
                    ws.cell(r, c).fill = zebra_fill
            ws.cell(r, qty_idx).fill = qty_fill

    # widths
    for i in range(1, len(TRIUNE_COLUMNS)+1):
        ws.column_dimensions[get_column_letter(i)].width = 18

    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()

def takeoff_pipeline(df_raw: pd.DataFrame, mapping: Dict[str,str]) -> pd.DataFrame:
    norm, _ = normalize(df_raw, mapping)
    grouped = apply_grouping_strict(norm)
    rows = build_rows_toprow(grouped)
    cols = [c for c in rows.columns if not c.startswith("_")]
    return rows[cols]

def export_zip_by_unit(df_raw: pd.DataFrame, mapping: Dict[str,str], selected_units: List[str],
                       header, model, product, zebra, qtygold, bold_cols) -> bytes:
    norm, _ = normalize(df_raw, mapping)
    if "UNIT" not in norm.columns:
        return b""
    mem = io.BytesIO()
    with ZipFile(mem, 'w') as zf:
        for u in selected_units:
            sub = norm[norm["UNIT"] == u].copy()
            if sub.empty: continue
            grouped = apply_grouping_strict(sub)
            rows = build_rows_toprow(grouped)
            xbytes = style_to_excel_bytes(rows, header, model, product, zebra, qtygold, bold_cols)
            safe_u = re.sub(r"[^A-Za-z0-9_\-]+", "_", str(u)) or "Unit"
            zf.writestr(f"{safe_u}_Triune.xlsx", xbytes)
    mem.seek(0)
    return mem.getvalue()

def sanitize_filename(s: str) -> str:
    s = str(s).strip().replace(" ", "_")
    return re.sub(r"[^A-Za-z0-9._-]+", "", s)

# ---------------------------
# Streamlit UI (NSW-style) + Sticky Run & Stable Mapping
# ---------------------------
st.set_page_config(page_title=APP_TITLE, layout="wide")
st.title(APP_TITLE)
st.markdown("Upload a raw CSV/XLSX takeoff and convert to the **Triune** formatted file.")

# Init state
if "ran" not in st.session_state:
    st.session_state.ran = False
if "formatted_df" not in st.session_state:
    st.session_state.formatted_df = None
if "selected_customer" not in st.session_state:
    st.session_state.selected_customer = "(None)"
if "project_name" not in st.session_state:
    st.session_state.project_name = ""
if "triune_mapping" not in st.session_state:
    st.session_state.triune_mapping = None
if "upload_sig" not in st.session_state:
    st.session_state.upload_sig = None

uploaded = st.file_uploader("Upload CSV or Excel", type=['csv','xlsx','xls'])

# ---- Sidebar controls (NSW-style) ----
st.sidebar.header("Options")
st.sidebar.markdown("### Colors")
header_color = st.sidebar.color_picker("Header / Grand Total", DEFAULT_COLORS["header"])
model_color = st.sidebar.color_picker("Model Total", DEFAULT_COLORS["model"])
product_color = st.sidebar.color_picker("Product Total", DEFAULT_COLORS["product"])
zebra_color = st.sidebar.color_picker("Alternating row", DEFAULT_COLORS["zebra"])
qty_color = st.sidebar.color_picker("QTY (detail rows)", DEFAULT_COLORS["qtygold"])

st.sidebar.markdown("### Bold columns (comma-separated)")
bold_input = st.sidebar.text_input("Columns to bold", value=BOLD_COLUMNS_DEFAULT)
bold_cols = [c.strip() for c in bold_input.split(",") if c.strip()]

st.sidebar.markdown("### Mapping editor (JSON)")
mapping_json = st.sidebar.text_area("Mapping JSON (target -> source). Leave empty to auto-detect.", value="", height=140)
if st.sidebar.button("Load mapping from JSON"):
    try:
        m = json.loads(mapping_json)
        st.session_state.triune_mapping = m  # persist
        st.sidebar.success("Mapping loaded and persisted.")
    except Exception as e:
        st.sidebar.error(f"Invalid JSON: {e}")

if st.sidebar.button("Clear saved mapping"):
    st.session_state.triune_mapping = None
    st.sidebar.info("Saved mapping cleared.")

st.sidebar.markdown("### Unit split (optional)")
unit_split = st.sidebar.checkbox("Enable unit split (generate one file per unit)", value=False)
include_empty_units = st.sidebar.checkbox("Include rows with empty units as their own file", value=False)

# ---- Read uploaded file robustly ----
df_in = None
if uploaded:
    df_in, read_err = read_uploaded_file(uploaded)
    if read_err:
        st.error(f"Failed to read file: {read_err}")
        st.stop()

# Helper to compute a signature of uploaded file's columns to detect change
def file_signature(df, name):
    cols = list(df.columns) if df is not None else []
    payload = name + "|" + "|".join(cols)
    return hashlib.md5(payload.encode("utf-8")).hexdigest()

if uploaded and df_in is not None:
    # Reset mapping if a *different* file (or different columns) is uploaded
    sig = file_signature(df_in, uploaded.name)
    if st.session_state.upload_sig != sig:
        st.session_state.upload_sig = sig
        # Start from auto-map for the new file; do not wipe existing manual mapping yet.
        # We'll seed the form from existing persisted mapping if keys match; else use auto.
        # (No change here; logic below handles seeding.)
        st.session_state.ran = False
        st.session_state.formatted_df = None

    # Auto-detect
    auto_map = detect_map(df_in)

    # Seed mapping to use:
    # 1) If we have a persisted triune_mapping, start from that overlayed on auto_map
    # 2) Otherwise start from auto_map
    mapping_base = auto_map.copy()
    if st.session_state.triune_mapping:
        for k,v in st.session_state.triune_mapping.items():
            mapping_base[k] = v

    st.subheader("Column mapping (target → source)")
    with st.form("mapping_form"):
        user_map = {}
        for c in TRIUNE_COLUMNS + ["UNIT"]:
            choices = [''] + list(df_in.columns)
            default = mapping_base.get(c) if mapping_base.get(c) in df_in.columns else ''
            user_map[c] = st.selectbox(c, choices, index=(choices.index(default) if default in choices else 0), key=f"map_{c}")
        save_map = st.form_submit_button("Apply mapping")

    if save_map:
        # Persist mapping so Generate + reruns use it
        st.session_state.triune_mapping = user_map
        st.success("Mapping applied and saved.")

    # Preview of mapped data (always uses the *current persisted* mapping if present)
    mapping_use = st.session_state.triune_mapping or mapping_base

    preview_build = pd.DataFrame()
    for c in TRIUNE_COLUMNS:
        src = mapping_use.get(c, "")
        if src and src in df_in.columns:
            preview_build[c] = df_in[src].astype(str).fillna('')
        else:
            preview_build[c] = ''
    st.markdown("**Preview of mapped data (first 20 rows)**")
    st.dataframe(preview_build.head(20), height=300)

    # Generate button sets sticky run and stores formatted df, using *persisted* mapping
    if st.button("Generate Triune files (preview + download)"):
        with st.spinner("Building Triune takeoff..."):
            formatted = takeoff_pipeline(df_in, mapping_use)
            st.session_state.formatted_df = formatted
            st.session_state.ran = True

    # If ran at least once, keep the results visible (sticky)
    if st.session_state.ran and st.session_state.formatted_df is not None:
        formatted = st.session_state.formatted_df

        st.subheader("Final Triune preview (first 200 rows)")
        st.dataframe(formatted.head(200), height=400)

        # -------- Naming form (stable) --------
        st.markdown("### Download naming")
        if "selected_customer" not in st.session_state:
            st.session_state.selected_customer = "(None)"
        if "project_name" not in st.session_state:
            st.session_state.project_name = ""

        with st.form("naming_form", clear_on_submit=False):
            customer = st.selectbox(
                "Customer (optional)",
                options=["(None)"] + list(CUSTOMER_ABBR.keys()),
                index=(["(None)"] + list(CUSTOMER_ABBR.keys())).index(st.session_state.selected_customer)
                if st.session_state.selected_customer in ["(None)"] + list(CUSTOMER_ABBR.keys()) else 0,
                key="customer_select"
            )
            project_name = st.text_input(
                "Project Name (optional)",
                value=st.session_state.project_name,
                key="project_input"
            )
            applied = st.form_submit_button("Apply Name")

        if applied:
            st.session_state.selected_customer = customer
            st.session_state.project_name = project_name

        # Decide base filename using saved state
        if st.session_state.selected_customer != "(None)" and st.session_state.project_name.strip():
            base = f"Takeoff_{CUSTOMER_ABBR[st.session_state.selected_customer]}-{st.session_state.project_name.strip()}"
        else:
            base = uploaded.name.rsplit(".",1)[0] + "_Triune"
        base_safe = sanitize_filename(base)

        # Build styled Excel + CSV using current sidebar styles
        xbytes = style_to_excel_bytes(formatted,
                                      header_hex=header_color,
                                      model_hex=model_color,
                                      product_hex=product_color,
                                      zebra_hex=zebra_color,
                                      qty_gold_hex=qty_color,
                                      bold_cols=bold_cols)
        csv_bytes = formatted.to_csv(index=False).encode('utf-8-sig')

        st.download_button("📥 Download styled Excel", data=xbytes,
                           file_name=f"{base_safe}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.download_button("📥 Download CSV", data=csv_bytes,
                           file_name=f"{base_safe}.csv", mime="text/csv")

        # Unit split ZIP
        unit_col = mapping_use.get("UNIT","")
        if unit_split and unit_col and unit_col in df_in.columns:
            units = df_in[unit_col].fillna('').unique().tolist()
            if not include_empty_units:
                units = [u for u in units if str(u).strip()!='']
            if units:
                zip_bytes = export_zip_by_unit(df_in, mapping_use, units,
                                               header_color, model_color, product_color, zebra_color, qty_color, bold_cols)
                st.download_button("📦 Download ZIP (one file per unit)",
                                   data=zip_bytes,
                                   file_name=f"{base_safe}_units.zip",
                                   mime="application/zip")
            else:
                st.info("UNIT column present, but no non-empty values detected.")
else:
    st.info("Upload a CSV or Excel file to begin.")
