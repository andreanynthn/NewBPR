"""Koneksi Google Drive, ETL parser, anti-duplikat, aturan bisnis, filter, dan lookup Stok LDC Source."""

MODULE_VERSION = "v24_sync_all_modules"

import hashlib
import io
import re
from datetime import datetime

import numpy as np
import pandas as pd
import streamlit as st
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload

from config import CANONICAL_PARQUET_COLS, ORDER, SCHEMA_VERSION


# ==============================================================================
# KONEKSI GOOGLE DRIVE & PARSING NAMA / HEADER
# ==============================================================================
def get_drive_service():
    cfg = st.secrets["gcp_oauth"]
    creds = Credentials(
        token=None,
        refresh_token=str(cfg["refresh_token"]).strip(),
        token_uri="https://oauth2.googleapis.com/token",
        client_id=str(cfg["client_id"]).strip(),
        client_secret=str(cfg["client_secret"]).strip(),
    )
    creds.refresh(Request())
    return build("drive", "v3", credentials=creds)


def extract_folder_id(raw_val: str) -> str:
    """Otomatis mengekstrak ID folder meskipun yang dimasukkan berupa URL lengkap."""
    s = str(raw_val or "").strip()
    m = re.search(r"/folders/([a-zA-Z0-9_-]+)", s)
    return m.group(1) if m else s


def _validate_ymd(y: int, m: int, d: int) -> str | None:
    try:
        return datetime(y, m, d).strftime("%Y-%m-%d")
    except ValueError:
        return None


def parse_date_from_filename(fname: str) -> str | None:
    """Ekstrak tanggal kalender YYYY-MM-DD murni dari NAMA FILE tanpa bergantung pada modifiedTime."""
    s = str(fname or "")
    stem = re.sub(r"\.(parquet|xlsx|xls|csv)$", "", s, flags=re.I)

    m_ymd = re.search(r"(?<!\d)(20\d{2})[-_.](\d{1,2})[-_.](\d{1,2})(?!\d)", stem)
    if m_ymd:
        valid = _validate_ymd(int(m_ymd.group(1)), int(m_ymd.group(2)), int(m_ymd.group(3)))
        if valid:
            return valid

    m_dmy = re.search(r"(?<!\d)(\d{1,2})[-_.](\d{1,2})[-_.](20\d{2})(?!\d)", stem)
    if m_dmy:
        valid = _validate_ymd(int(m_dmy.group(3)), int(m_dmy.group(2)), int(m_dmy.group(1)))
        if valid:
            return valid

    m_compact = re.search(r"(?<!\d)(20\d{2})(\d{2})(\d{2})(?!\d)", stem)
    if m_compact:
        valid = _validate_ymd(int(m_compact.group(1)), int(m_compact.group(2)), int(m_compact.group(3)))
        if valid:
            return valid

    return None


def normalize_header(val) -> str:
    return re.sub(r"[^a-z0-9]", "", str(val or "").lower())


def normalize_wilayah_key(val: str) -> str:
    """Normalisasi nama Wilayah agar konsisten untuk pencocokan persis (misal '02 - BANTEN' -> '02-BANTEN')."""
    s = str(val or "").upper().strip()
    s = re.sub(r"\s*-\s*", "-", s)
    s = re.sub(r"\s+", " ", s)
    return s


def extract_ldc_code(val: str) -> str:
    """
    Mengekstrak kode LDC kanonik dari kolom Source maupun Destination:
    - 'ldc005' / 'LDC 005' / 'LDC-005' / 'LDC005 Virtual Warehouse' -> 'LDC005'
    - 'LDC5' / 'ldc05' -> 'LDC005'
    - 'LDC-PPI' / 'LDCPPI' / 'LDC PPI Virtual Warehouse' -> 'LDC-PPI'
    - 'LDC-KP' / 'LDC-LP' -> 'LDC-KP' / 'LDC-LP'
    - Jika bukan LDC (misal 'PLANT' atau kosong) -> ''
    """
    s = str(val or "").upper().strip()
    if not s:
        return ""
    m_num = re.search(r"LDC\s*[-_]?\s*(\d{1,5})(?!\d)", s)
    if m_num:
        digits = m_num.group(1)
        return f"LDC{digits.zfill(3)}"
    m_tag = re.search(r"\bLDC\s*[-_ ]\s*(PPI|KP|LP)\b", s)
    if m_tag:
        return f"LDC-{m_tag.group(1)}"
    m_joined = re.search(r"\bLDC(PPI|KP|LP)\b", s)
    if m_joined:
        return f"LDC-{m_joined.group(1)}"
    return ""


def resolve_bpr_headers(columns) -> dict:
    """Pemetaan header fleksibel dengan pemisahan Kelompok Item dan Group Item."""
    normalized = [normalize_header(c) for c in columns]
    aliases = {
        "SKU_ID": ["SKU_ID", "SKU ID", "Kode Item"],
        "SKU_Desc": ["SKU_Desc", "SKU Name", "SKU Desc"],
        "Kelompok Item": ["Kelompok Item", "Kelompok_Item", "Kelompok"],
        "Group Item": ["Group Item", "Group_Item", "Group Name"],
        "Norm": ["Norm"],
        "Stock": ["Stock"],
        "Physical BP": ["Physical BP"],
        "Physical BP Color": ["Physical BP Color"],
        "GIT Transfer": ["GIT Transfer"],
        "Location_Type": ["Location_Type", "Location Type"],
        "Destination": ["Destination"],
        "Wilayah": ["Wilayah"],
        "Unit": ["Unit"],
        "Source": ["Source"],
        "BPRDate": ["BPRDate", "BPR_Date", "BPR Date", "Tanggal BPR", "Tanggal"],
    }
    required = {"SKU_ID", "SKU_Desc", "Norm", "Stock", "Location_Type", "Destination"}
    mapping = {}

    for target_col, opts in aliases.items():
        norm_opts = [normalize_header(o) for o in opts]
        found_idx = next((i for i, h in enumerate(normalized) if h in norm_opts), -1)
        if found_idx < 0:
            if target_col in required:
                raise ValueError(f"Kolom wajib tidak ditemukan: {opts[0]}")
            mapping[target_col] = None
        else:
            mapping[target_col] = columns[found_idx]
    return mapping


def to_number_or_nan(series: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(series):
        s = pd.to_numeric(series, errors="coerce")
    else:
        cleaned = series.astype(str).str.replace(",", "", regex=False).str.strip()
        cleaned = cleaned.replace({
            "": np.nan, "None": np.nan, "nan": np.nan, "null": np.nan,
            "#DIV/0!": np.nan, "#N/A": np.nan, "#VALUE!": np.nan,
            "inf": np.nan, "-inf": np.nan, "Infinity": np.nan, "-Infinity": np.nan,
        })
        s = pd.to_numeric(cleaned, errors="coerce")
    return s.replace([np.inf, -np.inf], np.nan)


def create_empty_bpr_df() -> pd.DataFrame:
    cols = CANONICAL_PARQUET_COLS + [
        "Norm_raw", "Stock_raw", "Site", "_excluded", "_color", "_loc_group", "_provinsi", "_bp_pct",
    ]
    return pd.DataFrame(columns=cols)


# ==============================================================================
# ANTI-DUPLIKAT & STANDARDISASI DATA
# ==============================================================================
def deduplicate_bpr_rows(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """Pagar Anti-Duplikat Internal berdasarkan kunci bisnis (BPRDate, SKU_ID, Location_Type, Destination, Unit)."""
    if df.empty:
        return df, 0

    before_cnt = len(df)
    has_key = (df["SKU_ID"].str.strip() != "") & (df["Destination"].str.strip() != "")

    df_keyed = df[has_key].copy()
    df_unkeyed = df[~has_key].copy()

    if not df_keyed.empty:
        df_keyed["_k_sku"] = df_keyed["SKU_ID"].str.upper().str.strip()
        df_keyed["_k_loc"] = df_keyed["Location_Type"].str.upper().str.strip()
        df_keyed["_k_dest"] = df_keyed["Destination"].str.upper().str.strip()
        df_keyed["_k_unit"] = df_keyed["Unit"].str.upper().str.strip()
        df_keyed["_k_date"] = df_keyed["BPRDate"].str.strip()
        df_keyed = df_keyed.drop_duplicates(
            subset=["_k_date", "_k_sku", "_k_loc", "_k_dest", "_k_unit"],
            keep="last",
        ).drop(columns=["_k_sku", "_k_loc", "_k_dest", "_k_unit", "_k_date"])

    if not df_unkeyed.empty:
        check_cols = [c for c in CANONICAL_PARQUET_COLS if c in df_unkeyed.columns]
        df_unkeyed = df_unkeyed.drop_duplicates(subset=check_cols, keep="last")

    cleaned = pd.concat([df_keyed, df_unkeyed], axis=0).sort_index().reset_index(drop=True)
    removed_cnt = max(0, before_cnt - len(cleaned))
    return cleaned, removed_cnt


def compute_bpr_content_fingerprint(df: pd.DataFrame) -> str:
    """Sidik jari SHA-256 deterministik dari isi data BPR (independen dari nama file Excel)."""
    if df.empty:
        return "empty"
    work = df.copy()
    for c in CANONICAL_PARQUET_COLS:
        if c not in work.columns:
            work[c] = ""
    work = work[CANONICAL_PARQUET_COLS].copy()
    for num_c in ["Norm", "Stock", "Physical BP", "GIT Transfer"]:
        work[num_c] = pd.to_numeric(work[num_c], errors="coerce").fillna(0.0).round(4)
    for str_c in [c for c in CANONICAL_PARQUET_COLS if c not in ["Norm", "Stock", "Physical BP", "GIT Transfer"]]:
        work[str_c] = work[str_c].fillna("").astype(str).str.strip()

    work = work.sort_values(
        by=["BPRDate", "SKU_ID", "Location_Type", "Destination", "Unit"],
        kind="mergesort",
    ).reset_index(drop=True)

    row_hashes = pd.util.hash_pandas_object(work, index=False).values.tobytes()
    return hashlib.sha256(row_hashes).hexdigest()


def extract_provinsi_from_wilayah(wilayah_val: str) -> str:
    """Mengekstrak kelompok Provinsi / Regional dari nama Wilayah untuk pasangan Tier 2 Interswitch."""
    s_norm = normalize_wilayah_key(wilayah_val)
    if not s_norm:
        return "LAINNYA"

    if s_norm in {"01-DKI", "02-BANTEN", "03-BODEBEK"} or re.search(
        r"\b(?:DKI|JAKARTA|BANTEN|BTN|BODEBEK|BDB|JABODETABEK)\b", s_norm
    ):
        return "JABODETABEK"

    s_clean = re.sub(r"^(?:90|R?\d{1,3})\s*[-–.:]\s*", "", s_norm).strip()
    s_clean = re.sub(r"^(?:WILAYAH|WIL|AREA|REGION)\s+", "", s_clean).strip()

    province_patterns = [
        (r"\b(JABAR|JAWA BARAT)\b", "JABAR"),
        (r"\b(JATENG|JAWA TENGAH)\b", "JATENG"),
        (r"\b(JATIM|JAWA TIMUR)\b", "JATIM"),
        (r"\b(DIY|JOGJA|YOGYAKARTA)\b", "DIY / YOGYAKARTA"),
        (r"\b(SUMUT|SUMATERA UTARA)\b", "SUMATERA UTARA"),
        (r"\b(SUMBAR|SUMATERA BARAT)\b", "SUMATERA BARAT"),
        (r"\b(SUMSEL|SUMATERA SELATAN)\b", "SUMATERA SELATAN"),
        (r"\b(SUMBAGUT)\b", "SUMBAGUT"),
        (r"\b(SUMBAGTENG)\b", "SUMBAGTENG"),
        (r"\b(SUMBAGSEL)\b", "SUMBAGSEL"),
        (r"\b(LAMPUNG)\b", "LAMPUNG"),
        (r"\b(KEPRI|KEPULAUAN RIAU)\b", "KEPULAUAN RIAU"),
        (r"\b(RIAU)\b", "RIAU"),
        (r"\b(JAMBI)\b", "JAMBI"),
        (r"\b(BENGKULU)\b", "BENGKULU"),
        (r"\b(ACEH|NAD)\b", "ACEH"),
        (r"\b(BABEL|BANGKA)\b", "BANGKA BELITUNG"),
        (r"\b(KALBAR|KALIMANTAN BARAT)\b", "KALIMANTAN BARAT"),
        (r"\b(KALTIM|KALIMANTAN TIMUR)\b", "KALIMANTAN TIMUR"),
        (r"\b(KALSEL|KALIMANTAN SELATAN)\b", "KALIMANTAN SELATAN"),
        (r"\b(KALTENG|KALIMANTAN TENGAH)\b", "KALIMANTAN TENGAH"),
        (r"\b(KALTARA|KALIMANTAN UTARA)\b", "KALIMANTAN UTARA"),
        (r"\b(SULSEL|SULAWESI SELATAN)\b", "SULAWESI SELATAN"),
        (r"\b(SULUT|SULAWESI UTARA)\b", "SULAWESI UTARA"),
        (r"\b(SULTENG|SULAWESI TENGAH)\b", "SULAWESI TENGAH"),
        (r"\b(SULTRA|SULAWESI TENGGARA)\b", "SULAWESI TENGGARA"),
        (r"\b(SULBAR|SULAWESI BARAT)\b", "SULAWESI BARAT"),
        (r"\b(GORONTALO)\b", "GORONTALO"),
        (r"\b(BALI)\b", "BALI"),
        (r"\b(NTB|NUSA TENGGARA BARAT|LOMBOK)\b", "NTB"),
        (r"\b(NTT|NUSA TENGGARA TIMUR|KUPANG)\b", "NTT"),
        (r"\b(MALUT|MALUKU UTARA)\b", "MALUKU UTARA"),
        (r"\b(MALUKU|AMBON)\b", "MALUKU"),
        (r"\b(PAPUA BARAT)\b", "PAPUA BARAT"),
        (r"\b(PAPUA)\b", "PAPUA"),
    ]
    for pat, label in province_patterns:
        if re.search(pat, s_clean):
            return label

    base = re.sub(
        r"\b(UTARA|SELATAN|BARAT|TIMUR|TENGAH|PUSAT|1|2|3|4|5|I|II|III|IV)\b",
        "",
        s_clean,
    )
    base = re.sub(r"[-–./]+", " ", base)
    base = re.sub(r"\s+", " ", base).strip()
    return base if base else s_clean


def apply_business_rules(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return create_empty_bpr_df()

    if "Norm_raw" not in df.columns:
        df["Norm_raw"] = to_number_or_nan(df["Norm"])
    if "Stock_raw" not in df.columns:
        df["Stock_raw"] = to_number_or_nan(df["Stock"])
    if "Kelompok Item" not in df.columns:
        df["Kelompok Item"] = ""

    df["_excluded"] = (df["Norm_raw"] == 0) & (df["Stock_raw"] == 0)

    is_po = df["SKU_Desc"].str.contains(r"\[PO\]", case=False, regex=True, na=False)
    clean_color = df["Physical BP Color"].str.replace(r"\s+", "", regex=True)
    clean_color = clean_color.replace({"LightBrown": "LightBrown", "DarkGrey": "DarkGrey"})
    df["_color"] = np.where(is_po, "Moss", clean_color)

    lt_upper = df["Location_Type"].str.upper().str.strip()
    wil_upper = df["Wilayah"].str.upper().str.strip()

    c1_ldc = lt_upper.isin(["LDC", "LDC-KP", "LDC-LP"])
    c2_ldc_ppi = lt_upper == "LDC-PPI"
    c3_depo_spm = (lt_upper == "DEPO") & wil_upper.str.contains("90", regex=False, na=False)
    c4_mor = (lt_upper == "DEPO") & wil_upper.str.contains("MOR-MOR", regex=False, na=False)
    c5_ppi = (lt_upper == "DEPO") & (
        wil_upper.str.contains("EPPI01", regex=False, na=False)
        | wil_upper.str.contains("ECOMMERCE PPI", regex=False, na=False)
    )
    c6_depo_umum = lt_upper == "DEPO"
    c7_ia = lt_upper == "MT"
    c8_agen_umum = lt_upper == "AGEN"

    df["_loc_group"] = np.select(
        [c1_ldc, c2_ldc_ppi, c3_depo_spm, c4_mor, c5_ppi, c6_depo_umum, c7_ia, c8_agen_umum],
        ["LDC", "LDC PPI", "DEPO SPM", "MOR", "PPI", "DEPO UMUM", "IA", "AGEN UMUM"],
        default="LAINNYA",
    )

    df["_provinsi"] = df["Wilayah"].map(extract_provinsi_from_wilayah)

    safe_norm = df["Norm"].where(df["Norm"] > 0, np.nan)
    ratio_series = ((df["Stock"] / safe_norm) * 100.0).replace([np.inf, -np.inf], np.nan)
    df["_bp_pct"] = np.where(
        ratio_series.notna(),
        ratio_series.round().astype("Int64").astype(str) + "%",
        "N/A",
    )
    return df


def ensure_bpr_schema(df_in: pd.DataFrame) -> pd.DataFrame:
    if df_in.empty:
        return create_empty_bpr_df()
    if "Kelompok Item" not in df_in.columns:
        df_in["Kelompok Item"] = ""
    if "Source" not in df_in.columns:
        df_in["Source"] = ""
    needed = {"_loc_group", "_color", "_excluded", "_provinsi"}
    if not needed.issubset(set(df_in.columns)):
        return apply_business_rules(df_in.copy())
    return df_in


def standardize_bpr_dataframe(raw_df: pd.DataFrame) -> pd.DataFrame:
    if len(raw_df) > 500000:
        raise ValueError("Jumlah baris melebihi batas aman 500.000 baris.")

    raw_df = raw_df.dropna(how="all").copy()
    if raw_df.empty:
        return create_empty_bpr_df()

    col_map = resolve_bpr_headers(list(raw_df.columns))

    df = pd.DataFrame()
    str_cols = [
        "SKU_ID", "SKU_Desc", "Kelompok Item", "Group Item", "Physical BP Color",
        "Location_Type", "Destination", "Wilayah", "Unit", "Source",
    ]
    for col in str_cols:
        src = col_map[col]
        if src is not None:
            df[col] = raw_df[src].fillna("").astype(str).str.strip()
        else:
            df[col] = ""

    if col_map["BPRDate"] is not None:
        raw_dates = raw_df[col_map["BPRDate"]]
        if pd.api.types.is_numeric_dtype(raw_dates):
            parsed_dt = pd.to_datetime(raw_dates, unit="D", origin="1899-12-30", errors="coerce")
        else:
            parsed_dt = pd.to_datetime(raw_dates, errors="coerce")
        df["BPRDate"] = np.where(
            parsed_dt.notna(),
            parsed_dt.dt.strftime("%Y-%m-%d"),
            raw_dates.fillna("").astype(str).str.strip(),
        )
    else:
        df["BPRDate"] = ""

    df["Norm_raw"] = to_number_or_nan(raw_df[col_map["Norm"]])
    df["Stock_raw"] = to_number_or_nan(raw_df[col_map["Stock"]])

    df["Norm"] = df["Norm_raw"].fillna(0.0)
    df["Stock"] = df["Stock_raw"].fillna(0.0)
    df["Physical BP"] = (
        to_number_or_nan(raw_df[col_map["Physical BP"]]).fillna(0.0) if col_map["Physical BP"] else 0.0
    )
    df["GIT Transfer"] = (
        to_number_or_nan(raw_df[col_map["GIT Transfer"]]).fillna(0.0) if col_map["GIT Transfer"] else 0.0
    )

    df, dup_removed = deduplicate_bpr_rows(df)

    df["Site"] = np.where(
        df["Location_Type"].str.upper() == "MT",
        df["Destination"].str.upper(),
        "",
    )

    out_df = apply_business_rules(df)
    out_df.attrs["dup_rows_removed"] = dup_removed
    return out_df


def parse_excel_or_csv_buffer(buffer: io.BytesIO, fname: str):
    if fname.lower().endswith(".csv"):
        sheet_used = "CSV"
        for hdr in [1, 0]:
            buffer.seek(0)
            try:
                cand_df = pd.read_csv(buffer, header=hdr)
                resolve_bpr_headers(list(cand_df.columns))
                return cand_df, sheet_used
            except Exception:
                continue
        buffer.seek(0)
        return pd.read_csv(buffer, header=1), sheet_used

    xl = pd.ExcelFile(buffer)
    sheet_used = next(
        (s for s in xl.sheet_names if s.strip().upper() == "BPR DETAIL"),
        xl.sheet_names[0],
    )
    for hdr in [1, 0]:
        try:
            cand_df = xl.parse(sheet_used, header=hdr)
            resolve_bpr_headers(list(cand_df.columns))
            return cand_df, sheet_used
        except Exception:
            continue
    return xl.parse(sheet_used, header=1), sheet_used


def extract_bpr_date_label(df: pd.DataFrame, fallback_filename: str = "") -> str:
    if "BPRDate" in df.columns:
        valid_dates = df["BPRDate"].dropna().astype(str).str.strip()
        valid_dates = valid_dates[valid_dates != ""]
        if not valid_dates.empty:
            first_val = valid_dates.iloc[0]
            dt = pd.to_datetime(first_val, errors="coerce")
            if pd.notna(dt):
                return dt.strftime("%Y-%m-%d")
            safe_str = re.sub(r'[\\/:*?"<>|]+', "-", first_val)
            if safe_str:
                return safe_str
    from_fname = parse_date_from_filename(fallback_filename)
    if from_fname:
        return from_fname
    return datetime.now().strftime("%Y-%m-%d")


def convert_df_to_parquet_bytes(df: pd.DataFrame) -> bytes:
    for c in CANONICAL_PARQUET_COLS:
        if c not in df.columns:
            df[c] = ""
    export_df = df[CANONICAL_PARQUET_COLS].copy()
    buf = io.BytesIO()
    export_df.to_parquet(buf, engine="pyarrow", index=False)
    buf.seek(0)
    return buf.getvalue()


# ==============================================================================
# KALKULASI WARNA BP & ENRICHMENT STOK LDC SOURCE
# ==============================================================================
def bp_color_calc(stock: float, norm: float) -> str:
    if norm <= 0:
        return "Tosca" if stock > 0 else "Black"
    p = stock / norm * 100.0
    if p <= 1:
        return "Black"
    if p < 33:
        return "Green"
    if p < 66:
        return "Yellow"
    if p <= 100:
        return "Red"
    if p < 133:
        return "Blue"
    if p < 167:
        return "LightBrown"
    if p <= 200:
        return "Brown"
    return "DarkGrey"


def get_avail_css_class(stock: float, norm: float, is_po: bool = False) -> str:
    cat = "Moss" if is_po else bp_color_calc(stock, norm)
    css_map = {
        "Black": "avail-black",
        "Green": "avail-green",
        "Yellow": "avail-yellow",
        "Red": "avail-red",
        "Blue": "avail-blue",
        "LightBrown": "avail-lbrown",
        "Brown": "avail-brown",
        "DarkGrey": "avail-dgrey",
        "Tosca": "avail-tosca",
        "Moss": "avail-moss",
    }
    return css_map.get(cat, "avail-dgrey")


def build_ldc_stock_lookup(raw_full_df: pd.DataFrame) -> tuple[dict, dict, dict, dict, list]:
    """
    Membangun indeks stok/norm/GIT seluruh LDC dari raw_full_df (bukan df_scope yang terfilter),
    supaya saat user filter AGEN/DEPO pun, stok LDC Source (misal LDC005) tetap ketemu.
    Mengembalikan:
      - by_code_sku_unit: {(ldc_code, sku_upper, unit_upper): (stock, norm, git)}
      - by_dest_sku_unit: {(dest_upper, sku_upper, unit_upper): (stock, norm, git)}
      - by_code_sku_any : {(ldc_code, sku_upper): (stock, norm, git)}
      - code_to_dest    : {ldc_code: 'LDC005 Virtual Warehouse'}
      - all_ldc_codes   : daftar kode LDC terurut
    """
    if raw_full_df is None or raw_full_df.empty:
        return {}, {}, {}, {}, []

    full = ensure_bpr_schema(raw_full_df)
    is_ldc_mask = full["_loc_group"].isin(["LDC", "LDC PPI"]) | full["Location_Type"].str.upper().str.startswith("LDC", na=False)
    ldc_df = full[is_ldc_mask].copy()
    if ldc_df.empty:
        return {}, {}, {}, {}, []

    ldc_df["_ldc_code"] = ldc_df["Destination"].map(extract_ldc_code)
    ldc_df["_sku_u"] = ldc_df["SKU_ID"].fillna("").astype(str).str.upper().str.strip()
    ldc_df["_unit_u"] = ldc_df["Unit"].fillna("").astype(str).str.upper().str.strip()
    ldc_df["_dest_u"] = ldc_df["Destination"].fillna("").astype(str).str.upper().str.strip()

    code_to_dest = {}
    for _, row in ldc_df[["_ldc_code", "Destination"]].drop_duplicates().iterrows():
        c_val = str(row["_ldc_code"]).strip()
        d_val = str(row["Destination"]).strip()
        if c_val and c_val not in code_to_dest:
            code_to_dest[c_val] = d_val

    by_code_sku_unit = {}
    grp_csu = ldc_df[ldc_df["_ldc_code"] != ""].groupby(
        ["_ldc_code", "_sku_u", "_unit_u"], as_index=False
    )[["Stock", "Norm", "GIT Transfer"]].sum()
    for _, r in grp_csu.iterrows():
        by_code_sku_unit[(r["_ldc_code"], r["_sku_u"], r["_unit_u"])] = (
            float(r["Stock"]), float(r["Norm"]), float(r["GIT Transfer"])
        )

    by_dest_sku_unit = {}
    grp_dsu = ldc_df.groupby(["_dest_u", "_sku_u", "_unit_u"], as_index=False)[
        ["Stock", "Norm", "GIT Transfer"]
    ].sum()
    for _, r in grp_dsu.iterrows():
        by_dest_sku_unit[(r["_dest_u"], r["_sku_u"], r["_unit_u"])] = (
            float(r["Stock"]), float(r["Norm"]), float(r["GIT Transfer"])
        )

    # Fallback hanya jika terdapat 1 unit tunggal untuk pasangan (ldc_code, sku_u)
    by_code_sku_any = {}
    grp_cs = ldc_df[ldc_df["_ldc_code"] != ""].groupby(
        ["_ldc_code", "_sku_u"], as_index=False
    ).agg(Stock=("Stock", "sum"), Norm=("Norm", "sum"), GIT=("GIT Transfer", "sum"), n_unit=("_unit_u", "nunique"))
    for _, r in grp_cs[grp_cs["n_unit"] == 1].iterrows():
        by_code_sku_any[(r["_ldc_code"], r["_sku_u"])] = (
            float(r["Stock"]), float(r["Norm"]), float(r["GIT"])
        )

    all_ldc_codes = sorted(code_to_dest.keys())
    return by_code_sku_unit, by_dest_sku_unit, by_code_sku_any, code_to_dest, all_ldc_codes


def enrich_with_ldc_source_stock(target_df: pd.DataFrame, raw_full_df: pd.DataFrame) -> tuple[pd.DataFrame, list]:
    """
    Menambahkan kolom stok LDC source pada target_df berdasarkan kolom 'Source'.
    Contoh: baris Agen Sulsel dengan Source='LDC005' akan mendapat:
      - _src_ldc_code: 'LDC005'
      - _src_ldc_dest: 'LDC005 Virtual Warehouse' (jika ada di data LDC)
      - _src_ldc_stock: stok SKU tsb di LDC005
      - _src_ldc_norm: norm SKU tsb di LDC005
      - _src_ldc_git: GIT SKU tsb di LDC005
      - _src_ldc_avb: % availability SKU tsb di LDC005
    Mengembalikan (enriched_df, sorted_unique_source_ldc_codes).
    """
    if target_df.empty:
        out = target_df.copy()
        out["_src_ldc_code"] = pd.Series(dtype=str)
        out["_src_ldc_dest"] = pd.Series(dtype=str)
        out["_src_ldc_stock"] = pd.Series(dtype=float)
        out["_src_ldc_norm"] = pd.Series(dtype=float)
        out["_src_ldc_git"] = pd.Series(dtype=float)
        out["_src_ldc_avb"] = pd.Series(dtype=float)
        return out, []

    out = target_df.copy()
    if "Source" not in out.columns:
        out["Source"] = ""

    by_csu, by_dsu, by_cs_any, code_to_dest, _ = build_ldc_stock_lookup(raw_full_df)

    src_codes = []
    src_dests = []
    src_stocks = []
    src_norms = []
    src_gits = []
    src_avbs = []

    for _, r in out.iterrows():
        raw_src = str(r.get("Source", "") or "").strip()
        src_u = raw_src.upper()
        ldc_code = extract_ldc_code(raw_src)
        sku_u = str(r.get("SKU_ID", "") or "").upper().strip()
        unit_u = str(r.get("Unit", "") or "").upper().strip()

        hit = None
        if ldc_code:
            hit = by_csu.get((ldc_code, sku_u, unit_u))
            if hit is None:
                hit = by_dsu.get((src_u, sku_u, unit_u))
            if hit is None:
                hit = by_cs_any.get((ldc_code, sku_u))
        elif src_u:
            hit = by_dsu.get((src_u, sku_u, unit_u))

        src_codes.append(ldc_code)
        src_dests.append(code_to_dest.get(ldc_code, raw_src if ldc_code else ""))

        if hit is not None:
            st_v, nm_v, gt_v = hit
            src_stocks.append(st_v)
            src_norms.append(nm_v)
            src_gits.append(gt_v)
            src_avbs.append((st_v / nm_v * 100.0) if nm_v > 0 else np.nan)
        else:
            src_stocks.append(np.nan)
            src_norms.append(np.nan)
            src_gits.append(np.nan)
            src_avbs.append(np.nan)

    out["_src_ldc_code"] = src_codes
    out["_src_ldc_dest"] = src_dests
    out["_src_ldc_stock"] = src_stocks
    out["_src_ldc_norm"] = src_norms
    out["_src_ldc_git"] = src_gits
    out["_src_ldc_avb"] = src_avbs

    unique_src_codes = sorted({c for c in src_codes if c})
    return out, unique_src_codes


# ==============================================================================
# CROSS-FILTERING & CACHE GOOGLE DRIVE
# ==============================================================================
def match_sku_search(series: pd.Series, query_text: str) -> pd.Series:
    """Pencarian Kode Item (SKU_ID): mendukung sebagian kode maupun multi-kode dipisah koma/titik koma/enter."""
    q = str(query_text or "").strip()
    if not q:
        return pd.Series(True, index=series.index)
    tokens = [t.strip() for t in re.split(r"[,;\n\r]+", q) if t.strip()]
    if not tokens:
        return pd.Series(True, index=series.index)
    pattern = "|".join(re.escape(t) for t in tokens)
    return series.astype(str).str.contains(pattern, case=False, regex=True, na=False)


def apply_all_cross_filters(
    df_in: pd.DataFrame,
    sel_lokasi: list,
    sel_wilayah: list,
    sel_depo: list,
    sel_kelompok: list,
    sku_query: str,
) -> pd.DataFrame:
    df_in = ensure_bpr_schema(df_in)
    if df_in.empty:
        return df_in
    sub = df_in
    if sel_lokasi:
        sub = sub[sub["_loc_group"].isin(sel_lokasi)]
    if sel_wilayah:
        sub = sub[sub["Wilayah"].isin(sel_wilayah)]
    if sel_depo:
        sub = sub[sub["Destination"].isin(sel_depo)]
    if sel_kelompok:
        sub = sub[sub["Kelompok Item"].isin(sel_kelompok)]
    if str(sku_query or "").strip():
        sub = sub[match_sku_search(sub["SKU_ID"], sku_query)]
    return sub


@st.cache_data(ttl=600, show_spinner=False)
def inspect_uploaded_excel_cached(file_bytes: bytes, file_name: str, _schema_v: str = SCHEMA_VERSION) -> dict:
    try:
        buf = io.BytesIO(file_bytes)
        raw_df, sheet_used = parse_excel_or_csv_buffer(buf, file_name)
        clean_df = standardize_bpr_dataframe(raw_df)
        if clean_df.empty:
            return {"ok": False, "error": "File Excel kosong atau tidak memiliki baris data BPR yang valid."}
        bpr_date_str = extract_bpr_date_label(clean_df, fallback_filename=file_name)
        clean_df["BPRDate"] = np.where(
            clean_df["BPRDate"].astype(str).str.strip() == "",
            bpr_date_str,
            clean_df["BPRDate"],
        )
        content_hash = compute_bpr_content_fingerprint(clean_df)
        dup_removed = int(clean_df.attrs.get("dup_rows_removed", 0))
        return {
            "ok": True,
            "sheet": sheet_used,
            "bpr_date": bpr_date_str,
            "row_count": len(clean_df),
            "dup_removed": dup_removed,
            "sha256": content_hash,
        }
    except Exception as e:
        return {"ok": False, "error": str(e)}


def upload_parquet_to_drive(
    folder_id: str,
    bpr_date_str: str,
    filename: str,
    parquet_bytes: bytes,
    content_sha256: str,
) -> str:
    service = get_drive_service()

    all_in_folder = []
    page_token = None
    while True:
        res = service.files().list(
            q=f"'{folder_id}' in parents and trashed = false",
            pageSize=1000,
            pageToken=page_token,
            fields="nextPageToken, files(id, name, modifiedTime)",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute()
        all_in_folder.extend(res.get("files", []))
        page_token = res.get("nextPageToken")
        if not page_token:
            break

    same_date_files = [
        f for f in all_in_folder
        if str(f.get("name", "")).lower().endswith(".parquet")
        and (
            str(f.get("name", "")) == filename
            or parse_date_from_filename(str(f.get("name", ""))) == bpr_date_str
        )
    ]

    media = MediaIoBaseUpload(
        io.BytesIO(parquet_bytes),
        mimetype="application/octet-stream",
        resumable=True,
    )
    props_meta = {"bpr_sha256": content_sha256, "bpr_date": bpr_date_str}

    if same_date_files:
        same_date_files.sort(
            key=lambda x: (1 if str(x.get("name", "")) == filename else 0, str(x.get("modifiedTime", ""))),
            reverse=True,
        )
        primary_file = same_date_files[0]
        service.files().update(
            fileId=primary_file["id"],
            body={"name": filename, "properties": props_meta},
            media_body=media,
            supportsAllDrives=True,
        ).execute()

        for extra_f in same_date_files[1:]:
            try:
                service.files().update(
                    fileId=extra_f["id"],
                    body={"trashed": True},
                    supportsAllDrives=True,
                ).execute()
            except Exception:
                pass

        return "diperbarui (overwrite tanpa duplikat) di Google Drive"
    else:
        meta = {
            "name": filename,
            "parents": [folder_id],
            "properties": props_meta,
        }
        service.files().create(
            body=meta,
            media_body=media,
            fields="id",
            supportsAllDrives=True,
        ).execute()
        return "tersimpan otomatis ke Google Drive"


@st.cache_data(ttl=3600, show_spinner="Memeriksa daftar file Parquet BPR di Google Drive...")
def list_bpr_parquet_catalog(folder_id: str, _schema_v: str = SCHEMA_VERSION) -> list:
    service = get_drive_service()
    query = f"'{folder_id}' in parents and trashed = false"

    all_files = []
    page_token = None
    while True:
        res = service.files().list(
            q=query,
            pageSize=1000,
            pageToken=page_token,
            fields="nextPageToken, files(id, name, mimeType, modifiedTime, properties)",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute()
        all_files.extend(res.get("files", []))
        page_token = res.get("nextPageToken")
        if not page_token:
            break

    parquet_files = [f for f in all_files if str(f.get("name", "")).lower().endswith(".parquet")]
    target_files = parquet_files if parquet_files else [
        f for f in all_files if re.search(r"\.(xlsx|xls|csv)$", str(f.get("name", "")), re.I)
    ]

    by_date = {}
    for f in target_files:
        fname = str(f.get("name", ""))
        mod_iso = str(f.get("modifiedTime", ""))
        props = f.get("properties") or {}
        parsed_date = parse_date_from_filename(fname)
        has_name_date = 1 if parsed_date is not None else 0

        if not parsed_date:
            parsed_date = mod_iso[:10] if len(mod_iso) >= 10 else "1970-01-01"

        is_pq = 1 if fname.lower().endswith(".parquet") else 0
        dup_tiebreak = (is_pq, mod_iso)

        if parsed_date not in by_date or dup_tiebreak > by_date[parsed_date]["_tie"]:
            by_date[parsed_date] = {
                "bpr_date": parsed_date,
                "has_name_date": has_name_date,
                "id": f["id"],
                "name": fname,
                "modifiedTime": mod_iso,
                "sha256": str(props.get("bpr_sha256", "") or ""),
                "_tie": dup_tiebreak,
            }

    catalog = sorted(
        by_date.values(),
        key=lambda x: (x["has_name_date"], x["bpr_date"]),
        reverse=True,
    )
    return catalog


@st.cache_data(ttl=3600, show_spinner="Memuat data BPR...")
def load_bpr_file_by_id(file_id: str, fname: str, mod_time: str, _schema_v: str = SCHEMA_VERSION):
    service = get_drive_service()
    request = service.files().get_media(fileId=file_id)
    buffer = io.BytesIO()
    downloader = MediaIoBaseDownload(buffer, request)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    buffer.seek(0)

    if fname.lower().endswith(".parquet"):
        raw_df = pd.read_parquet(buffer)
        sheet_used = "PARQUET"
    else:
        raw_df, sheet_used = parse_excel_or_csv_buffer(buffer, fname)

    df = standardize_bpr_dataframe(raw_df)

    fallback_date = parse_date_from_filename(fname) or ""
    if "BPRDate" not in df.columns:
        df["BPRDate"] = fallback_date
    elif fallback_date:
        df["BPRDate"] = np.where(df["BPRDate"].astype(str).str.strip() == "", fallback_date, df["BPRDate"])

    try:
        dt = datetime.fromisoformat(mod_time.replace("Z", "+00:00"))
        mod_time_str = dt.strftime("%d %b %Y %H:%M:%S")
    except Exception:
        mod_time_str = mod_time

    return df, sheet_used, mod_time_str


@st.cache_data(ttl=3600, show_spinner=False)
def build_trend_df(
    catalog: list,
    target_date: str,
    period_choice: str,
    sel_lokasi: list,
    sel_wilayah: list,
    sel_depo: list,
    sel_kelompok: list,
    sku_query: str,
    _schema_v: str = SCHEMA_VERSION,
) -> pd.DataFrame:
    if period_choice == "30 Hari (MTD)":
        month_prefix = target_date[:7]
        eligible = [
            item for item in catalog
            if item["bpr_date"] <= target_date and item["bpr_date"].startswith(month_prefix)
        ]
        eligible_asc = sorted(eligible, key=lambda x: x["bpr_date"])[-30:]
    else:
        eligible = [item for item in catalog if item["bpr_date"] <= target_date]
        eligible_asc = sorted(eligible, key=lambda x: x["bpr_date"])[-7:]

    rows = []
    for item in eligible_asc:
        try:
            day_df, _, _ = load_bpr_file_by_id(
                item["id"], item["name"], item["modifiedTime"], _schema_v=SCHEMA_VERSION
            )
            day_df = ensure_bpr_schema(day_df)
            if day_df.empty:
                continue

            sub = apply_all_cross_filters(
                day_df, sel_lokasi, sel_wilayah, sel_depo, sel_kelompok, sku_query
            )
            n_val = float(sub["Norm"].sum())
            s_val = float(sub["Stock"].sum())
            avail_val = (s_val / n_val * 100.0) if n_val > 0 else 0.0

            active_sub = sub[~sub["_excluded"]]
            total_pts = int(len(active_sub))

            row_dict = {
                "Tanggal": item["bpr_date"],
                "Norm": n_val,
                "Stock": s_val,
                "Availability": avail_val,
                "Total_Titik": total_pts,
            }
            for c in ORDER:
                cnt_c = int((active_sub["_color"] == c).sum()) if total_pts > 0 else 0
                pct_c = (cnt_c / total_pts * 100.0) if total_pts > 0 else 0.0
                row_dict[f"cnt_{c}"] = cnt_c
                row_dict[f"pct_{c}"] = pct_c

            rows.append(row_dict)
        except Exception:
            continue

    return pd.DataFrame(rows)
