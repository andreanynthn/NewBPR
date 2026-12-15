import hashlib
import io
import re
import time
from datetime import datetime
import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
import streamlit.components.v1 as components
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload

try:
    from google import genai
    HAS_GENAI_SDK = True
except ImportError:
    genai = None
    HAS_GENAI_SDK = False

# ==============================================================================
# 1. KONFIGURASI GLOBAL, SAKLAR MENU, LOGO & PALET WARNA
# ==============================================================================
OT_LOGO_URL = "https://www.ot.id/_next/image?url=%2Fot-logo.png&w=256&q=75"
SCHEMA_VERSION = "v20_top10_depo_availability_bars"

# Ubah menjadi True jika sewaktu-waktu menu Interswitch Recommendation ingin dimunculkan kembali di sidebar
SHOW_STANDALONE_INTERSWITCH_MENU = False

SLIDE_SEQUENCE = ["ALL", "LDC", "DEPO UMUM", "DEPO SPM", "AGEN UMUM"]
SLIDE_INTERVAL_SEC = 20

# Konfigurasi 4 Sheet Area untuk Export Batch Suggest Interswitch (Khusus DEPO UMUM)
BATCH_INTERSWITCH_SHEETS = [
    {
        "sheet_name": "Jabodetabek",
        "desc": "01-DKI, 02-BANTEN, 03-BODEBEK",
        "wilayah_list": ["01-DKI", "02-BANTEN", "03-BODEBEK"],
    },
    {
        "sheet_name": "Jabar",
        "desc": "11-JABAR SELATAN, 13-JABAR UTARA, 15-JABAR TENGAH",
        "wilayah_list": ["11-JABAR SELATAN", "13-JABAR UTARA", "15-JABAR TENGAH"],
    },
    {
        "sheet_name": "Jateng",
        "desc": "21-JATENG UTARA, 22-JATENG BARAT, 23-JATENG SELATAN",
        "wilayah_list": ["21-JATENG UTARA", "22-JATENG BARAT", "23-JATENG SELATAN"],
    },
    {
        "sheet_name": "Jatim",
        "desc": "31-JATIM UTARA, 32-JATIM TENGAH, 33-JATIM SELATAN",
        "wilayah_list": ["31-JATIM UTARA", "32-JATIM TENGAH", "33-JATIM SELATAN"],
    },
]

st.set_page_config(
    page_title="OT Replenishment System - UPA",
    page_icon=OT_LOGO_URL,
    layout="wide",
    initial_sidebar_state="expanded",
)

COLORS = {
    "Black": "#000000",
    "Green": "#00FF00",
    "Yellow": "#FFFF00",
    "Red": "#FF0000",
    "Blue": "#0000FF",
    "LightBrown": "#BF9000",
    "Brown": "#783F04",
    "DarkGrey": "#666666",
    "Tosca": "#6FDBE3",
    "Moss": "#254B12",
}

FONTS = {
    "Black": "#FFFFFF",
    "Green": "#000000",
    "Yellow": "#000000",
    "Red": "#FFFFFF",
    "Blue": "#FFFFFF",
    "LightBrown": "#000000",
    "Brown": "#FFFFFF",
    "DarkGrey": "#FFFFFF",
    "Tosca": "#000000",
    "Moss": "#FFFFFF",
}

ORDER = [
    "Black", "Green", "Yellow", "Red", "Blue",
    "LightBrown", "Brown", "DarkGrey", "Tosca", "Moss"
]

LABEL = {
    "LightBrown": "Light Brown",
    "DarkGrey": "Dark Grey",
    "Moss": "Hijau Lumut",
}

LOC_GROUP_OPTIONS = [
    "LDC",
    "LDC PPI",
    "DEPO SPM",
    "MOR",
    "PPI",
    "DEPO UMUM",
    "IA",
    "AGEN UMUM",
]

BASE_MENU_ITEMS = [
    "Executive Summary",
    "Shortage Stock",
    "On Stock",
    "Excess Stock",
    "Undefined Stock",
    "Discontinuing Stock",
    "Interswitch Recommendation",
    "Unknown Data",
    "Download Excel Tren BPR",
    "Upload Data BPR",
    "How To Use",
]

MENU_ITEMS = (
    BASE_MENU_ITEMS
    if SHOW_STANDALONE_INTERSWITCH_MENU
    else [m for m in BASE_MENU_ITEMS if m != "Interswitch Recommendation"]
)

CANONICAL_PARQUET_COLS = [
    "SKU_ID", "SKU_Desc", "Kelompok Item", "Group Item", "Norm", "Stock",
    "Physical BP", "Physical BP Color", "GIT Transfer",
    "Location_Type", "Destination", "Wilayah", "Unit", "Source", "BPRDate"
]

# ==============================================================================
# 1B. GLOBAL CSS: KONTRAS LIGHT/DARK MODE & WARNA DINAMIS AVAILABILITY STOK
# ==============================================================================
st.markdown(
    """
    <style>
    .stApp, .stApp p, .stApp span, .stApp label, .stApp div,
    .stApp h1, .stApp h2, .stApp h3, .stApp h4 {
        color: var(--text-color);
    }
    .kpi-card-title {
        font-size: 0.84rem;
        font-weight: 600;
        color: var(--text-color);
        opacity: 0.85;
        margin-bottom: 8px;
    }
    .kpi-sub-label {
        font-size: 0.72rem;
        font-weight: 500;
        color: var(--text-color);
        opacity: 0.78;
        margin-bottom: 2px;
    }
    .kpi-num-val {
        font-size: 1.18rem;
        font-weight: 700;
        color: var(--text-color);
        white-space: nowrap;
    }
    .kpi-avail-val {
        font-size: 1.18rem;
        font-weight: 800;
        white-space: nowrap;
        padding: 1px 7px;
        border-radius: 6px;
        display: inline-block;
    }
    .slide-banner {
        padding: 7px 14px;
        border-radius: 8px;
        background: rgba(2, 132, 199, 0.14);
        border: 1px solid rgba(2, 132, 199, 0.45);
        font-size: 0.9rem;
        font-weight: 600;
        margin-bottom: 8px;
    }
    .ai-insight-box {
        padding: 12px 16px;
        border-radius: 8px;
        background: rgba(99, 102, 241, 0.08);
        border-left: 4px solid #6366F1;
        margin-top: 8px;
        line-height: 1.55;
    }
    .guide-case-box {
        padding: 12px 16px;
        border-radius: 8px;
        background: rgba(2, 132, 199, 0.07);
        border-left: 4px solid #0284C7;
        margin-top: 6px;
        margin-bottom: 10px;
        line-height: 1.55;
    }
    .guide-table {
        width: 100%;
        border-collapse: collapse;
        font-size: 0.88rem;
        margin-top: 6px;
    }
    .guide-table th {
        text-align: left;
        padding: 9px 12px;
        background: rgba(148, 163, 184, 0.18);
        border-bottom: 2px solid rgba(148, 163, 184, 0.4);
        font-weight: 700;
    }
    .guide-table td {
        padding: 8px 12px;
        border-bottom: 1px solid rgba(148, 163, 184, 0.22);
        vertical-align: middle;
    }

    /* Warna Dinamis Availability Stok sesuai Range Warna BPR (Kontras Optimal Light & Dark) */
    .avail-black  { color: #FFFFFF !important; background-color: #111827; border: 1px solid #4B5563; }
    .avail-green  { color: #15803D !important; background-color: rgba(34, 197, 94, 0.14); }
    .avail-yellow { color: #A16207 !important; background-color: rgba(234, 179, 8, 0.18); }
    .avail-red    { color: #DC2626 !important; background-color: rgba(239, 68, 68, 0.14); }
    .avail-blue   { color: #1D4ED8 !important; background-color: rgba(59, 130, 246, 0.14); }
    .avail-lbrown { color: #92400E !important; background-color: rgba(217, 119, 6, 0.16); }
    .avail-brown  { color: #78350F !important; background-color: rgba(146, 64, 14, 0.16); }
    .avail-dgrey  { color: #374151 !important; background-color: rgba(107, 114, 128, 0.16); }
    .avail-tosca  { color: #0E7490 !important; background-color: rgba(6, 182, 212, 0.16); }

    @media (prefers-color-scheme: dark) {
        .avail-black  { color: #F9FAFB !important; background-color: #000000; border: 1px solid #6B7280; }
        .avail-green  { color: #4ADE80 !important; background-color: rgba(34, 197, 94, 0.16); }
        .avail-yellow { color: #FACC15 !important; background-color: rgba(234, 179, 8, 0.18); }
        .avail-red    { color: #F87171 !important; background-color: rgba(239, 68, 68, 0.18); }
        .avail-blue   { color: #60A5FA !important; background-color: rgba(59, 130, 246, 0.18); }
        .avail-lbrown { color: #FBBF24 !important; background-color: rgba(217, 119, 6, 0.18); }
        .avail-brown  { color: #F59E0B !important; background-color: rgba(180, 83, 9, 0.22); }
        .avail-dgrey  { color: #D1D5DB !important; background-color: rgba(156, 163, 175, 0.18); }
        .avail-tosca  { color: #22D3EE !important; background-color: rgba(6, 182, 212, 0.18); }
    }
    [data-theme="dark"] .avail-black  { color: #F9FAFB !important; background-color: #000000; border: 1px solid #6B7280; }
    [data-theme="dark"] .avail-green  { color: #4ADE80 !important; background-color: rgba(34, 197, 94, 0.16); }
    [data-theme="dark"] .avail-yellow { color: #FACC15 !important; background-color: rgba(234, 179, 8, 0.18); }
    [data-theme="dark"] .avail-red    { color: #F87171 !important; background-color: rgba(239, 68, 68, 0.18); }
    [data-theme="dark"] .avail-blue   { color: #60A5FA !important; background-color: rgba(59, 130, 246, 0.18); }
    [data-theme="dark"] .avail-lbrown { color: #FBBF24 !important; background-color: rgba(217, 119, 6, 0.18); }
    [data-theme="dark"] .avail-brown  { color: #F59E0B !important; background-color: rgba(180, 83, 9, 0.22); }
    [data-theme="dark"] .avail-dgrey  { color: #D1D5DB !important; background-color: rgba(156, 163, 175, 0.18); }
    [data-theme="dark"] .avail-tosca  { color: #22D3EE !important; background-color: rgba(6, 182, 212, 0.18); }
    </style>
    """,
    unsafe_allow_html=True,
)


def _read_secret_flexible(key_candidates: tuple) -> str | None:
    """Membaca kunci dari top-level st.secrets maupun di dalam section (misal [gcp_oauth])."""
    try:
        for key_name in key_candidates:
            if key_name in st.secrets:
                val = str(st.secrets[key_name]).strip()
                if val:
                    return val

        for sec_key in st.secrets:
            sec_val = st.secrets[sec_key]
            if isinstance(sec_val, dict) or hasattr(sec_val, "__contains__"):
                for key_name in key_candidates:
                    if key_name in sec_val:
                        val = str(sec_val[key_name]).strip()
                        if val:
                            return val
    except Exception:
        pass
    return None


def get_expected_upload_password() -> str:
    return _read_secret_flexible(("UPLOAD_PASSWORD", "upload_password")) or "OT2026"


def get_gemini_api_key() -> str | None:
    return _read_secret_flexible(("GEMINI_API_KEY", "gemini_api_key"))


def render_page_header_with_logo(title_text: str, subtitle_text: str):
    """Menampilkan logo OT ukuran besar di setiap header menu."""
    st.markdown(
        f"""
        <div style="display:flex; align-items:center; gap:16px; margin-bottom:2px;">
            <img src="{OT_LOGO_URL}" alt="OT Logo" style="height:60px; width:auto; object-fit:contain; border-radius:8px; background:rgba(255,255,255,0.95); padding:2px 6px; box-shadow:0 1px 4px rgba(0,0,0,0.12);" />
            <div>
                <div style="font-size:1.82rem; font-weight:700; line-height:1.15; color:var(--text-color);">{title_text}</div>
                <div style="font-size:0.86rem; opacity:0.82; color:var(--text-color); margin-top:2px;">{subtitle_text}</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def trigger_app_rerun():
    """Memicu full-app rerun meskipun dipanggil dari dalam fragment."""
    try:
        st.rerun(scope="app")
    except TypeError:
        st.rerun()


# ==============================================================================
# 2. KONEKSI GOOGLE DRIVE (READ & WRITE), ANTI-DUPLIKAT & ETL PARSER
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
        dt = datetime(y, m, d)
        return dt.strftime("%Y-%m-%d")
    except ValueError:
        return None


def parse_date_from_filename(fname: str) -> str | None:
    """
    Ekstrak tanggal kalender YYYY-MM-DD murni dari NAMA FILE
    (misal BPR_ALL _2026-12-11.parquet -> 2026-12-11), tanpa bergantung pada modifiedTime.
    """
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
            "inf": np.nan, "-inf": np.nan, "Infinity": np.nan, "-Infinity": np.nan
        })
        s = pd.to_numeric(cleaned, errors="coerce")
    return s.replace([np.inf, -np.inf], np.nan)


def create_empty_bpr_df() -> pd.DataFrame:
    """Menghasilkan kerangka DataFrame kosong agar UI tetap tampil blank tanpa error."""
    cols = CANONICAL_PARQUET_COLS + [
        "Norm_raw", "Stock_raw", "Site", "_excluded", "_color", "_loc_group", "_provinsi", "_bp_pct"
    ]
    return pd.DataFrame(columns=cols)


def deduplicate_bpr_rows(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """
    Pagar Anti-Duplikat Internal:
    - Untuk baris lengkap (SKU_ID & Destination terisi), hapus duplikat berdasarkan
      kunci bisnis (BPRDate, SKU_ID, Location_Type, Destination, Unit).
    - Untuk baris tidak lengkap (Unknown Data), hanya hapus jika 100% identik di seluruh kolom.
    """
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
    """
    Menghasilkan sidik jari SHA-256 deterministik dari isi data BPR (terlepas dari nama file Excel),
    untuk mendeteksi apakah 1 file yang sama sedang di-upload 2 kali.
    """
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


def standardize_bpr_dataframe(raw_df: pd.DataFrame) -> pd.DataFrame:
    """Membersihkan raw dataframe menjadi struktur standar + anti-duplikat + aturan bisnis."""
    if len(raw_df) > 500000:
        raise ValueError("Jumlah baris melebihi batas aman 500.000 baris.")

    raw_df = raw_df.dropna(how="all").copy()
    if raw_df.empty:
        return create_empty_bpr_df()

    col_map = resolve_bpr_headers(list(raw_df.columns))

    df = pd.DataFrame()
    str_cols = [
        "SKU_ID", "SKU_Desc", "Kelompok Item", "Group Item", "Physical BP Color",
        "Location_Type", "Destination", "Wilayah", "Unit", "Source"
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
    df["Physical BP"] = to_number_or_nan(raw_df[col_map["Physical BP"]]).fillna(0.0) if col_map["Physical BP"] else 0.0
    df["GIT Transfer"] = to_number_or_nan(raw_df[col_map["GIT Transfer"]]).fillna(0.0) if col_map["GIT Transfer"] else 0.0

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
    """Membaca Excel/CSV dengan deteksi otomatis baris header (baris 2 lalu fallback baris 1)."""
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
    """Mengambil tanggal dari kolom BPRDate, dengan fallback ke tanggal pada nama file Excel sebelum tanggal hari ini."""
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
    """Menyimpan kolom kanonik BPR ke format Parquet di memori."""
    for c in CANONICAL_PARQUET_COLS:
        if c not in df.columns:
            df[c] = ""
    export_df = df[CANONICAL_PARQUET_COLS].copy()
    buf = io.BytesIO()
    export_df.to_parquet(buf, engine="pyarrow", index=False)
    buf.seek(0)
    return buf.getvalue()


@st.cache_data(ttl=600, show_spinner=False)
def inspect_uploaded_excel_cached(file_bytes: bytes, file_name: str, _schema_v: str = SCHEMA_VERSION) -> dict:
    """Memeriksa & mem-parsing file Excel yang dipilih user sekali saja (cached) untuk deteksi duplikat."""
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
    """
    Menyimpan file Parquet ke Google Drive dengan pagar anti-duplikat:
    - Jika file dengan tanggal BPR yang sama sudah ada (termasuk variasi nama file),
      timpa file kanonik dan pindahkan sisa file duplikat tanggal yang sama ke Trash.
    """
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
    """
    Mengambil SELURUH daftar file Parquet di Google Drive (dengan paginasi penuh)
    dan mengurutkannya murni berdasarkan TANGGAL PADA NAMA FILE Parquet (terbaru di atas),
    bukan berdasarkan date modified.
    """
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
    """Mengunduh dan mem-parsing satu file BPR spesifik dari Google Drive."""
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


def extract_provinsi_from_wilayah(wilayah_val: str) -> str:
    """
    Mengekstrak kelompok Provinsi / Regional dari nama Wilayah untuk pasangan Tier 2 Interswitch.
    - 01-DKI, 02-BANTEN, 03-BODEBEK -> JABODETABEK
    - 11-JABAR SELATAN, 13-JABAR UTARA, 15-JABAR TENGAH -> JABAR
    - 21-JATENG UTARA, 22-JATENG BARAT, 23-JATENG SELATAN -> JATENG
    - 31-JATIM UTARA, 32-JATIM TENGAH, 33-JATIM SELATAN -> JATIM
    """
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


def ensure_bpr_schema(df_in: pd.DataFrame) -> pd.DataFrame:
    """Pengaman otomatis jika DataFrame dari cache/parquet lama belum memiliki kolom aturan bisnis terbaru."""
    if df_in.empty:
        return create_empty_bpr_df()
    if "Kelompok Item" not in df_in.columns:
        df_in["Kelompok Item"] = ""
    needed = {"_loc_group", "_color", "_excluded", "_provinsi"}
    if not needed.issubset(set(df_in.columns)):
        return apply_business_rules(df_in.copy())
    return df_in


def match_sku_search(series: pd.Series, query_text: str) -> pd.Series:
    """Pencarian Kode Item (SKU_ID): mendukung sebagian kode maupun multi-kode dipisah koma."""
    q = str(query_text or "").strip()
    if not q:
        return pd.Series(True, index=series.index)
    tokens = [t.strip() for t in q.split(",") if t.strip()]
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
    """Menerapkan multi-select Lokasi, Wilayah, Depo, Kelompok Item, dan search bar Kode Item."""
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
    """Menyusun data tren 7 Hari atau 30 Hari (Month to Date) sesuai seluruh filter aktif (ter-cache)."""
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


# ==============================================================================
# 3. ATURAN BISNIS INTI, PEMBAGIAN 8 KATEGORI LOKASI & ENGINE INTERSWITCH 2-TIER
# ==============================================================================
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


def bp_color_calc(stock: float, norm: float) -> str:
    """Replika fungsi bpColor(stock, norm) di Index.html."""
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


def get_avail_css_class(stock: float, norm: float) -> str:
    """Menentukan class CSS dinamis Availability Stock sesuai range warna BPR."""
    cat = bp_color_calc(stock, norm)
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
    }
    return css_map.get(cat, "avail-dgrey")


def run_interswitch_2tier(df_all: pd.DataFrame) -> pd.DataFrame:
    """
    Simulasi Interswitch Depo-to-Depo:
    - Prioritas 1: Wilayah yang Sama
    - Prioritas 2: Beda Wilayah (1 Provinsi / 1 Regional, misal 01-DKI <-> 02-BANTEN <-> 03-BODEBEK)
    - Stock Pengirim & Stock Tujuan ditampilkan sesuai stok BPR awal (tidak berkurang per baris),
      namun total Suggest Interswitch per pengirim tetap dibatasi <= Excess (Stock - 133% Norm).
    """
    df_all = ensure_bpr_schema(df_all)
    if df_all.empty:
        return pd.DataFrame()

    depo = df_all[
        (df_all["Location_Type"].str.upper() == "DEPO")
        & (~df_all["_excluded"])
        & (~df_all["SKU_Desc"].str.contains(r"\[PO\]", case=False, regex=True, na=False))
        & (df_all["Unit"].str.upper() == "KRT")
    ].copy()

    if depo.empty:
        return pd.DataFrame()

    depo["_is_spm"] = depo["_loc_group"] == "DEPO SPM"
    priority_color = {"Black": 0, "Green": 1}
    recs = []

    for (sku_id, provinsi, is_spm), grp in depo.groupby(
        ["SKU_ID", "_provinsi", "_is_spm"], sort=False
    ):
        records = grp.to_dict("records")

        donors = [
            {
                "rec": r,
                "rem_avail": r["Stock"] - r["Norm"] * 1.33,
                "curr_stock": r["Stock"],
            }
            for r in records
            if r["Norm"] > 0 and r["Stock"] > r["Norm"] * 1.33
        ]
        donors.sort(key=lambda x: x["rem_avail"], reverse=True)

        receivers = [
            {
                "rec": r,
                "rem_need": max(0.0, r["Norm"] - r["Stock"] - r["GIT Transfer"]),
                "curr_stock": r["Stock"],
                "prio": priority_color[r["_color"]],
            }
            for r in records
            if r["Norm"] > 0 and r["_color"] in priority_color
        ]
        receivers = [rv for rv in receivers if rv["rem_need"] > 0]
        receivers.sort(key=lambda x: (x["prio"], -x["rem_need"]))

        if not donors or not receivers:
            continue

        for tier_idx, tier_label in [
            (1, "Wilayah yang Sama"),
            (2, "Beda Wilayah (1 Provinsi)"),
        ]:
            for d_obj in donors:
                if d_obj["rem_avail"] <= 0:
                    continue
                d = d_obj["rec"]
                for t_obj in receivers:
                    if d_obj["rem_avail"] <= 0:
                        break
                    if t_obj["rem_need"] <= 0:
                        continue
                    t = t_obj["rec"]
                    if d["Destination"] == t["Destination"]:
                        continue

                    same_wil = normalize_wilayah_key(d["Wilayah"]) == normalize_wilayah_key(t["Wilayah"])
                    if tier_idx == 1 and not same_wil:
                        continue
                    if tier_idx == 2 and same_wil:
                        continue

                    qty = min(d_obj["rem_avail"], t_obj["rem_need"])
                    if qty <= 0:
                        continue

                    sender_orig = d["Stock"]
                    sender_after = d_obj["curr_stock"] - qty
                    receiver_orig = t["Stock"]
                    receiver_after = t_obj["curr_stock"] + qty

                    recs.append({
                        "_tier_order": tier_idx,
                        "Tipe Wilayah": tier_label,
                        "Provinsi": provinsi,
                        "SKU": d["SKU_ID"],
                        "SKU Name": d["SKU_Desc"],
                        "Wilayah Pengirim": d["Wilayah"],
                        "Depo Pengirim": d["Destination"],
                        "Norm Pengirim": d["Norm"],
                        "Stock Pengirim": sender_orig,
                        "GIT Transfer Pengirim": d["GIT Transfer"],
                        "senderBefore": bp_color_calc(sender_orig, d["Norm"]),
                        "senderAfter": bp_color_calc(sender_after, d["Norm"]),
                        "Wilayah Tujuan": t["Wilayah"],
                        "Depo Tujuan": t["Destination"],
                        "receiverBefore": bp_color_calc(receiver_orig, t["Norm"]),
                        "receiverAfter": bp_color_calc(receiver_after, t["Norm"]),
                        "Suggest Interswitch": qty,
                        "Norm Tujuan": t["Norm"],
                        "Stock Tujuan": receiver_orig,
                        "GIT Transfer Tujuan": t["GIT Transfer"],
                    })

                    d_obj["rem_avail"] -= qty
                    d_obj["curr_stock"] = sender_after
                    t_obj["rem_need"] -= qty
                    t_obj["curr_stock"] = receiver_after

    if not recs:
        return pd.DataFrame()

    res_df = pd.DataFrame(recs)
    res_df = res_df.sort_values(
        ["_tier_order", "SKU", "Wilayah Tujuan", "Depo Tujuan"],
        ascending=[True, True, True, True],
    ).reset_index(drop=True)
    return res_df


@st.cache_data(ttl=3600, show_spinner=False)
def get_cached_interswitch(file_id: str, fname: str, mod_time: str, _schema_v: str = SCHEMA_VERSION) -> pd.DataFrame:
    """Shared cache Interswitch agar 50 user bersamaan tidak menghitung ulang simulasi."""
    full_df, _, _ = load_bpr_file_by_id(file_id, fname, mod_time, _schema_v=_schema_v)
    return run_interswitch_2tier(full_df)


# ==============================================================================
# 3B. GEMINI AI EXECUTIVE BRIEFING BUILDER (DINAMIS SESUAI FILTER AKTIF)
# ==============================================================================
def build_ai_executive_prompt(
    bpr_date: str,
    filter_summary: str,
    trend_period: str,
    uniq_sku: int,
    norm_lda: float,
    stock_lda: float,
    git_lda: float,
    norm_l: float,
    stock_l: float,
    git_l: float,
    norm_d: float,
    stock_d: float,
    git_d: float,
    trend_df: pd.DataFrame,
    ldc_df: pd.DataFrame,
    depo_agen_df: pd.DataFrame,
    all_inter_df: pd.DataFrame,
    raw_full_df: pd.DataFrame,
    active_wilayah: list,
    active_depo: list,
    active_kelompok: list,
    active_sku_q: str,
) -> str:
    """Merangkum seluruh metrik terfilter menjadi prompt ringkas untuk Gemini."""
    avail_lda = (stock_lda / norm_lda * 100.0) if norm_lda > 0 else 0.0
    avail_l = (stock_l / norm_l * 100.0) if norm_l > 0 else 0.0
    avail_d = (stock_d / norm_d * 100.0) if norm_d > 0 else 0.0

    trend_lines = []
    if not trend_df.empty:
        first_r = trend_df.iloc[0]
        last_r = trend_df.iloc[-1]
        first_exc = first_r["pct_LightBrown"] + first_r["pct_Brown"] + first_r["pct_DarkGrey"]
        last_exc = last_r["pct_LightBrown"] + last_r["pct_Brown"] + last_r["pct_DarkGrey"]
        trend_lines.append(
            f"- Periode {trend_period}: {first_r['Tanggal']} s/d {last_r['Tanggal']} ({len(trend_df)} hari data)"
        )
        trend_lines.append(
            f"- Availability: {first_r['Availability']:.1f}% → {last_r['Availability']:.1f}% "
            f"(Delta: {last_r['Availability'] - first_r['Availability']:+.1f}%)"
        )
        trend_lines.append(
            f"- Proporsi Black (Stockout): {first_r['pct_Black']:.1f}% → {last_r['pct_Black']:.1f}% | "
            f"Green (Near Stockout): {first_r['pct_Green']:.1f}% → {last_r['pct_Green']:.1f}% | "
            f"Excess (LightBrown+Brown+DarkGrey): {first_exc:.1f}% → {last_exc:.1f}%"
        )
    else:
        trend_lines.append("- Data tren historis belum tersedia.")

    def _summarize_colors(sub: pd.DataFrame, label: str) -> str:
        if sub.empty:
            return f"- {label}: Tidak ada data pada filter ini."
        act = sub[~sub["_excluded"]]
        tot = len(act)
        if tot == 0:
            return f"- {label}: 0 titik aktif."
        cnt_b = int((act["_color"] == "Black").sum())
        cnt_g = int((act["_color"] == "Green").sum())
        cnt_on = int(act["_color"].isin(["Yellow", "Red", "Blue"]).sum())
        cnt_ex = int(act["_color"].isin(["LightBrown", "Brown", "DarkGrey"]).sum())
        cnt_to = int((act["_color"] == "Tosca").sum())
        cnt_po = int((act["_color"] == "Moss").sum())
        return (
            f"- {label} ({tot:,} titik aktif): Black {cnt_b:,} ({cnt_b/tot*100:.1f}%), "
            f"Green {cnt_g:,} ({cnt_g/tot*100:.1f}%), On Stock {cnt_on:,} ({cnt_on/tot*100:.1f}%), "
            f"Excess {cnt_ex:,} ({cnt_ex/tot*100:.1f}%), Undefined/Tosca {cnt_to:,}, Discontinuing/[PO] {cnt_po:,}"
        )

    def _top5_lines(sub: pd.DataFrame, cats: list, mode: str) -> str:
        if sub.empty:
            return "  (Kosong)"
        cand = sub[
            (sub["_color"].isin(cats))
            & (~sub["_excluded"])
            & (sub["Unit"].str.upper() == "KRT")
        ].copy()
        if cand.empty:
            return "  (Kosong)"
        if mode == "shortage":
            cand["_q"] = np.maximum(0.0, cand["Norm"] - cand["Stock"] - cand["GIT Transfer"])
        else:
            cand["_q"] = np.maximum(0.0, cand["Stock"] - cand["Norm"])
        cand = cand[cand["_q"] > 0].sort_values("_q", ascending=False).head(5)
        if cand.empty:
            return "  (Kosong)"
        out_l = []
        for _, r in cand.iterrows():
            out_l.append(
                f"  * [{r['SKU_ID']}] {r['SKU_Desc']} @ {r['Destination']} ({r['Wilayah']}): "
                f"Norm {r['Norm']:,.0f}, Stock {r['Stock']:,.0f} ({r['_bp_pct']}), "
                f"GIT {r['GIT Transfer']:,.0f}, {'Gap' if mode == 'shortage' else 'Excess'} {r['_q']:,.0f} KRT"
            )
        return "\n".join(out_l)

    inter_summary_lines = []
    try:
        if not all_inter_df.empty:
            inter_sub = all_inter_df
            if active_wilayah:
                inter_sub = inter_sub[
                    inter_sub["Wilayah Pengirim"].isin(active_wilayah)
                    | inter_sub["Wilayah Tujuan"].isin(active_wilayah)
                ]
            if active_depo:
                inter_sub = inter_sub[
                    inter_sub["Depo Pengirim"].isin(active_depo)
                    | inter_sub["Depo Tujuan"].isin(active_depo)
                ]
            if active_kelompok and not raw_full_df.empty:
                valid_skus_kel = set(
                    raw_full_df[raw_full_df["Kelompok Item"].isin(active_kelompok)]["SKU_ID"].unique()
                )
                inter_sub = inter_sub[inter_sub["SKU"].isin(valid_skus_kel)]
            if str(active_sku_q or "").strip():
                inter_sub = inter_sub[match_sku_search(inter_sub["SKU"], active_sku_q)]

            if not inter_sub.empty:
                tot_rec = len(inter_sub)
                tot_krt = float(inter_sub["Suggest Interswitch"].sum())
                same_w = int((inter_sub["Tipe Wilayah"] == "Wilayah yang Sama").sum())
                diff_w = int((inter_sub["Tipe Wilayah"] == "Beda Wilayah (1 Provinsi)").sum())
                inter_summary_lines.append(
                    f"- Total Peluang Interswitch Terfilter: {tot_rec:,} rute ({tot_krt:,.0f} KRT) "
                    f"→ {same_w:,} rute Wilayah yang Sama, {diff_w:,} rute Beda Wilayah (1 Provinsi)."
                )
                top_inter = inter_sub.sort_values("Suggest Interswitch", ascending=False).head(3)
                for _, ir in top_inter.iterrows():
                    inter_summary_lines.append(
                        f"  * [{ir['SKU']}] {ir['SKU Name']}: {ir['Depo Pengirim']} → {ir['Depo Tujuan']} "
                        f"({ir['Suggest Interswitch']:,.0f} KRT | {ir['Tipe Wilayah']})"
                    )
            else:
                inter_summary_lines.append("- Tidak ada rekomendasi Interswitch pada kombinasi filter ini.")
        else:
            inter_summary_lines.append("- Tidak ada rekomendasi Interswitch pada tanggal ini.")
    except Exception:
        inter_summary_lines.append("- Simulasi Interswitch tidak tersedia.")

    prompt = f"""Anda adalah Senior Supply Chain & Inventory Replenishment Analyst untuk Orang Tua (OT) Group.
Analisis ringkasan data BPR (Buffer Penetration Report) berikut yang SUDAH DIFILTER sesuai pilihan user, lalu buat Executive Summary & Rekomendasi Aksi yang tajam, konkret, dan siap dibaca manajemen.

KONTEKS FILTER AKTIF:
- Tanggal BPR: {bpr_date}
- Filter Aktif: {filter_summary}

1. RINGKASAN KPI (SATUAN KRT):
- Unique SKU Terfilter: {uniq_sku:,} SKU
- Total LDC, DEPO & AGEN: Norm {norm_lda:,.0f} | Stock {stock_lda:,.0f} | GIT {git_lda:,.0f} | Availability {avail_lda:.1f}%
- LDC (LDC & LDC PPI): Norm {norm_l:,.0f} | Stock {stock_l:,.0f} | GIT {git_l:,.0f} | Availability {avail_l:.1f}%
- DEPO Umum & SPM: Norm {norm_d:,.0f} | Stock {stock_d:,.0f} | GIT {git_d:,.0f} | Availability {avail_d:.1f}%

2. PERGERAKAN TREN ({trend_period}):
{chr(10).join(trend_lines)}

3. DISTRIBUSI WARNA BPR (TITIK AKTIF):
{_summarize_colors(ldc_df, 'LDC')}
{_summarize_colors(depo_agen_df, 'Depo & Agen')}

4. TOP 5 SHORTAGE STOCK (BLACK & GREEN):
LDC:
{_top5_lines(ldc_df, ['Black', 'Green'], 'shortage')}
Depo & Agen:
{_top5_lines(depo_agen_df, ['Black', 'Green'], 'shortage')}

5. TOP 5 EXCESS STOCK (LIGHT BROWN, BROWN, DARK GREY):
LDC:
{_top5_lines(ldc_df, ['LightBrown', 'Brown', 'DarkGrey'], 'excess')}
Depo & Agen:
{_top5_lines(depo_agen_df, ['LightBrown', 'Brown', 'DarkGrey'], 'excess')}

6. PELUANG INTERSWITCH DEPO-TO-DEPO:
{chr(10).join(inter_summary_lines)}

INSTRUKSI OUTPUT:
Tulis dalam Bahasa Indonesia profesional yang lugas, langsung ke poin tanpa basa-basi pembuka, dalam tepat 4 poin bernomor terstruktur:
1. **Kondisi Kesehatan Stok & Availability:** Soroti tingkat Availability dan proporsi Black/Green vs Excess pada scope filter aktif.
2. **Arah Tren & Perubahan Risiko:** Jelaskan pergerakan tren dibanding awal periode (membaik atau memburuk pada titik kritis).
3. **Prioritas Penanganan Shortage & GIT:** Sebutkan kode SKU, nama produk, dan lokasi spesifik dengan gap terbesar, bedakan mana yang sudah ter-cover GIT besar dan mana yang GIT-nya masih 0/minim sehingga butuh replenishment segera.
4. **Rekomendasi Interswitch & Pengendalian Excess:** Rekomendasikan langkah realokasi stok Depo-to-Depo atau penahanan supply pada lokasi excess sesuai data di atas.
"""
    return prompt


@st.cache_data(ttl=3600, show_spinner=False)
def generate_gemini_summary_cached(prompt_text: str, _schema_v: str = SCHEMA_VERSION) -> str:
    """Memanggil Gemini API (dengan shared cache antar user untuk kombinasi filter yang identik)."""
    if not HAS_GENAI_SDK:
        raise RuntimeError(
            "Library `google-genai` belum terinstal. Pastikan `google-genai` sudah ditambahkan ke `requirements.txt`."
        )
    api_key = get_gemini_api_key()
    if not api_key:
        raise RuntimeError(
            "`GEMINI_API_KEY` belum ditemukan di Streamlit Secrets. Tambahkan `GEMINI_API_KEY = \"...\"` di Settings -> Secrets."
        )

    client = genai.Client(api_key=api_key)
    response = client.models.generate_content(
        model="gemini-3.5-flash-lite",
        contents=prompt_text,
    )
    res_txt = str(getattr(response, "text", "") or "").strip()
    if not res_txt:
        raise RuntimeError("Gemini tidak mengembalikan teks respons. Silakan coba lagi.")
    return res_txt


# ==============================================================================
# 4. HELPER STYLING TABEL, TAMPILAN INTERSWITCH & EXPORT EXCEL (XLSX)
# ==============================================================================
def style_bp_badge(df_display: pd.DataFrame, col_name: str, color_series: pd.Series):
    if df_display.empty:
        return df_display

    def _cell_style(idx):
        c = color_series.loc[idx]
        bg = COLORS.get(c, "#888888")
        fg = FONTS.get(c, "#FFFFFF")
        return f"background-color: {bg}; color: {fg}; font-weight: bold; text-align: center;"

    return df_display.style.apply(
        lambda s: [_cell_style(i) for i in s.index], subset=[col_name]
    )


def build_category_excel(df_sub: pd.DataFrame) -> bytes:
    """Export Excel kategori BPR (12 kolom ber-styling termasuk Kelompok Item & Group Item)."""
    out = pd.DataFrame({
        "SKU": df_sub["SKU_ID"],
        "SKU Name": df_sub["SKU_Desc"],
        "Kelompok Item": df_sub["Kelompok Item"] if "Kelompok Item" in df_sub.columns else "",
        "Group Item": df_sub["Group Item"],
        "Norm (KRT)": df_sub["Norm"],
        "Stock (KRT)": df_sub["Stock"],
        "Physical BP": df_sub["_bp_pct"],
        "Physical BP Color": df_sub["_color"].map(lambda c: "Hijau Lumut" if c == "Moss" else LABEL.get(c, c)),
        "GIT Transfer (KRT)": df_sub["GIT Transfer"],
        "Location Type": df_sub["Location_Type"],
        "Destination": df_sub["Destination"],
        "Wilayah": df_sub["Wilayah"],
    })

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        out.to_excel(writer, sheet_name="Data", index=False)
        ws = writer.sheets["Data"]

        widths = [14, 42, 22, 24, 14, 14, 14, 18, 16, 18, 38, 22]
        for idx, w in enumerate(widths, start=1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = w

        header_fill = PatternFill("solid", fgColor="011834")
        header_font = Font(bold=True, color="FFFFFF")
        gold_border = Border(bottom=Side(style="medium", color="FCCD64"))

        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = gold_border

        excel_palette = {
            "Black": ("000000", "FFFFFF"), "Green": ("00FF00", "000000"),
            "Yellow": ("FFFF00", "000000"), "Red": ("FF0000", "FFFFFF"),
            "Blue": ("0000FF", "FFFFFF"), "Light Brown": ("BF9000", "000000"),
            "Brown": ("783F04", "FFFFFF"), "Dark Grey": ("666666", "FFFFFF"),
            "Tosca": ("6FDBE3", "000000"), "Hijau Lumut": ("254B12", "FFFFFF"),
        }

        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for c_idx in [5, 6, 9]:
                row[c_idx - 1].number_format = "#,##0"
            row[6].alignment = Alignment(horizontal="center", vertical="center")
            color_val = str(row[7].value or "")
            if color_val in excel_palette:
                bg, fg = excel_palette[color_val]
                row[7].fill = PatternFill("solid", fgColor=bg)
                row[7].font = Font(bold=True, color=fg)
                row[7].alignment = Alignment(horizontal="center", vertical="center")

    buf.seek(0)
    return buf.getvalue()


def build_trend_export_excel(df_trend_rows: pd.DataFrame) -> bytes:
    """Export Excel multi-tanggal tren BPR lengkap dengan styling."""
    out = pd.DataFrame({
        "Tanggal BPR": df_trend_rows["BPRDate"],
        "SKU": df_trend_rows["SKU_ID"],
        "SKU Name": df_trend_rows["SKU_Desc"],
        "Kelompok Item": df_trend_rows["Kelompok Item"] if "Kelompok Item" in df_trend_rows.columns else "",
        "Group Item": df_trend_rows["Group Item"],
        "Location Type": df_trend_rows["Location_Type"],
        "Wilayah": df_trend_rows["Wilayah"],
        "Destination": df_trend_rows["Destination"],
        "Unit": df_trend_rows["Unit"],
        "Norm (KRT)": df_trend_rows["Norm"],
        "Stock (KRT)": df_trend_rows["Stock"],
        "Physical BP": df_trend_rows["_bp_pct"],
        "Physical BP Color": df_trend_rows["_color"].map(lambda c: "Hijau Lumut" if c == "Moss" else LABEL.get(c, c)),
        "GIT Transfer (KRT)": df_trend_rows["GIT Transfer"],
    })

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        out.to_excel(writer, sheet_name="Trend_BPR", index=False)
        ws = writer.sheets["Trend_BPR"]
        ws.auto_filter.ref = f"A1:N{ws.max_row}"

        widths = [14, 14, 40, 22, 24, 16, 22, 36, 10, 14, 14, 14, 18, 16]
        for idx, w in enumerate(widths, start=1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = w

        header_fill = PatternFill("solid", fgColor="011834")
        header_font = Font(bold=True, color="FCCD64")
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        excel_palette = {
            "Black": ("000000", "FFFFFF"), "Green": ("00FF00", "000000"),
            "Yellow": ("FFFF00", "000000"), "Red": ("FF0000", "FFFFFF"),
            "Blue": ("0000FF", "FFFFFF"), "Light Brown": ("BF9000", "000000"),
            "Brown": ("783F04", "FFFFFF"), "Dark Grey": ("666666", "FFFFFF"),
            "Tosca": ("6FDBE3", "000000"), "Hijau Lumut": ("254B12", "FFFFFF"),
        }

        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for c_idx in [10, 11, 14]:
                row[c_idx - 1].number_format = "#,##0"
            row[11].alignment = Alignment(horizontal="center", vertical="center")
            color_val = str(row[12].value or "")
            if color_val in excel_palette:
                bg, fg = excel_palette[color_val]
                row[12].fill = PatternFill("solid", fgColor=bg)
                row[12].font = Font(bold=True, color=fg)
                row[12].alignment = Alignment(horizontal="center", vertical="center")

    buf.seek(0)
    return buf.getvalue()


def _populate_interswitch_worksheet(ws, sub_title: str, inter_df: pd.DataFrame, empty_msg: str):
    """Mengisi satu worksheet Excel dengan format standar Interswitch OT (16 kolom)."""
    headers = [
        "Tipe Wilayah", "SKU", "SKU Name", "Wilayah Pengirim", "Depo Pengirim",
        "Norm Pengirim (KRT)", "Stock Pengirim (KRT)", "GIT Transfer Pengirim (KRT)",
        "Status Pengirim", "Wilayah Tujuan", "Depo Tujuan", "Status Tujuan",
        "Suggest Interswitch (KRT)", "Norm Tujuan (KRT)", "Stock Tujuan (KRT)",
        "GIT Transfer Tujuan (KRT)",
    ]

    ws.append(["OT REPLENISHMENT SYSTEM - UPA"])
    ws.append([sub_title])
    ws.append(headers)

    last_col = len(headers)
    widths = [24, 14, 38, 20, 34, 17, 17, 21, 24, 20, 34, 24, 23, 17, 17, 21]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 28

    ws["A1"].fill = PatternFill("solid", fgColor="011834")
    ws["A1"].font = Font(bold=True, color="FFFFFF", sz=13)
    ws["A1"].alignment = Alignment(vertical="center")

    ws["A2"].fill = PatternFill("solid", fgColor="EAF0F6")
    ws["A2"].font = Font(italic=True, color="24364D", sz=10)
    ws["A2"].alignment = Alignment(vertical="center")

    for cell in ws[3]:
        cell.fill = PatternFill("solid", fgColor="011834")
        cell.font = Font(bold=True, color="FCCD64", sz=10)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    if inter_df.empty:
        ws.append([empty_msg])
        ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=last_col)
        ws["A4"].font = Font(italic=True, color="475569", sz=10)
        ws["A4"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[4].height = 24
        return

    for _, r in inter_df.iterrows():
        ws.append([
            r["Tipe Wilayah"], r["SKU"], r["SKU Name"], r["Wilayah Pengirim"], r["Depo Pengirim"],
            r["Norm Pengirim"], r["Stock Pengirim"], r["GIT Transfer Pengirim"],
            f"{r['senderBefore']} → {r['senderAfter']}",
            r["Wilayah Tujuan"], r["Depo Tujuan"],
            f"{r['receiverBefore']} → {r['receiverAfter']}",
            r["Suggest Interswitch"], r["Norm Tujuan"], r["Stock Tujuan"],
            r["GIT Transfer Tujuan"],
        ])

    last_row = ws.max_row
    ws.auto_filter.ref = f"A3:{openpyxl.utils.get_column_letter(last_col)}{last_row}"

    bp_excel = {
        "Black": ("000000", "FFFFFF"), "Green": ("00FF00", "000000"),
        "Yellow": ("FFFF00", "000000"), "Red": ("FF0000", "FFFFFF"),
        "Blue": ("0000FF", "FFFFFF"), "LightBrown": ("BF9000", "000000"),
        "Brown": ("783F04", "FFFFFF"), "DarkGrey": ("666666", "FFFFFF"),
        "Tosca": ("6FDBE3", "000000"), "Moss": ("254B12", "FFFFFF"),
    }

    for idx_row in range(4, last_row + 1):
        rec = inter_df.iloc[idx_row - 4]
        for c_num in [6, 7, 8, 13, 14, 15, 16]:
            ws.cell(row=idx_row, column=c_num).number_format = "#,##0"

        tipe_cell = ws.cell(row=idx_row, column=1)
        if rec["Tipe Wilayah"] == "Wilayah yang Sama":
            tipe_cell.fill = PatternFill("solid", fgColor="DCFCE7")
            tipe_cell.font = Font(bold=True, color="166534")
        else:
            tipe_cell.fill = PatternFill("solid", fgColor="FEF3C7")
            tipe_cell.font = Font(bold=True, color="92400E")
        tipe_cell.alignment = Alignment(horizontal="center", vertical="center")

        for col_idx, status_key in [(9, rec["senderAfter"]), (12, rec["receiverAfter"])]:
            bg, fg = bp_excel.get(status_key, ("D9E1F2", "24364D"))
            cell = ws.cell(row=idx_row, column=col_idx)
            cell.fill = PatternFill("solid", fgColor=bg)
            cell.font = Font(bold=True, color=fg)
            cell.alignment = Alignment(horizontal="center", vertical="center")

        qty_cell = ws.cell(row=idx_row, column=13)
        qty_cell.fill = PatternFill("solid", fgColor="FFF5DF")
        qty_cell.font = Font(bold=True, color="011834")


def build_interswitch_excel(inter_df: pd.DataFrame) -> bytes:
    """Export Excel Interswitch single-sheet standar."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Interswitch"
    _populate_interswitch_worksheet(
        ws,
        "INTERSWITCH RECOMMENDATION | Prioritas 1: Wilayah yang Sama • Prioritas 2: Beda Wilayah (1 Provinsi)",
        inter_df,
        "Tidak ditemukan rekomendasi transfer Depo-to-Depo.",
    )
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def _populate_interswitch_guide_sheet(ws, bpr_date: str, area_stats: list):
    """Membuat sheet 'Panduan & Logic Suggest' yang rapi & mudah dibaca koor wilayah."""
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 48
    ws.column_dimensions["C"].width = 62

    thin_side = Side(style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    navy_fill = PatternFill("solid", fgColor="011834")
    sub_fill = PatternFill("solid", fgColor="EAF0F6")
    sec_fill = PatternFill("solid", fgColor="1E3A5F")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")

    ws.append(["OT REPLENISHMENT SYSTEM - UPA | PANDUAN LOGIC SUGGEST & CARA BACA DATA"])
    ws.append([f"Tanggal Analisis BPR: {bpr_date} • Filter Lokasi: Khusus DEPO UMUM • Satuan: Karton (KRT)"])
    ws.merge_cells("A1:C1")
    ws.merge_cells("A2:C2")
    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 20

    ws["A1"].fill = navy_fill
    ws["A1"].font = Font(bold=True, color="FFFFFF", sz=13)
    ws["A1"].alignment = Alignment(vertical="center")

    ws["A2"].fill = sub_fill
    ws["A2"].font = Font(italic=True, color="1E293B", sz=10)
    ws["A2"].alignment = Alignment(vertical="center")

    ws.append([])

    def _add_section_header(title_txt: str, col_headers: list):
        r_sec = ws.max_row + 1
        ws.append([title_txt])
        ws.merge_cells(start_row=r_sec, start_column=1, end_row=r_sec, end_column=3)
        ws.row_dimensions[r_sec].height = 22
        ws.cell(row=r_sec, column=1).fill = sec_fill
        ws.cell(row=r_sec, column=1).font = Font(bold=True, color="FCCD64", sz=11)
        ws.cell(row=r_sec, column=1).alignment = Alignment(vertical="center")

        r_hdr = ws.max_row + 1
        ws.append(col_headers)
        ws.row_dimensions[r_hdr].height = 22
        for c_i in range(1, 4):
            c = ws.cell(row=r_hdr, column=c_i)
            c.fill = navy_fill
            c.font = Font(bold=True, color="FFFFFF", sz=10)
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = cell_border

    def _add_rows(rows_data: list):
        for idx, row_vals in enumerate(rows_data):
            r_num = ws.max_row + 1
            ws.append(row_vals)
            max_lines = max(
                1,
                max(len(str(v)) // (24 if i == 0 else (42 if i == 1 else 56)) + 1 for i, v in enumerate(row_vals)),
            )
            ws.row_dimensions[r_num].height = max(22, max_lines * 15)
            for c_i in range(1, 4):
                c = ws.cell(row=r_num, column=c_i)
                c.font = Font(bold=(c_i == 1), color="0F172A", sz=10)
                c.alignment = Alignment(vertical="top", wrap_text=True)
                c.border = cell_border
                if idx % 2 == 1:
                    c.fill = zebra_fill

    _add_section_header(
        "1. RINGKASAN CAKUPAN AREA & REKAP SUGGEST INTERSWITCH (KHUSUS DEPO UMUM)",
        ["Nama Sheet", "Cakupan Wilayah Kriteria", "Ringkasan Hasil Suggest pada Tanggal BPR Ini"],
    )
    _add_rows(area_stats)
    ws.append([])

    _add_section_header(
        "2. CARA KERJA LOGIC SUGGEST INTERSWITCH (ALGORITMA 2-TIER)",
        ["Komponen Logic", "Aturan / Rumus Perhitungan", "Penjelasan Operasional di Lapangan"],
    )
    logic_rows = [
        [
            "Scope Lokasi & Produk",
            "Location_Type = DEPO (kategori DEPO UMUM), Unit = KRT, bukan item [PO], serta mengecualikan baris Norm = 0 & Stock = 0.",
            "Rekomendasi transfer murni dilakukan antar-DEPO UMUM dalam satuan Karton (KRT). Item Discontinuing ([PO]) dan DEPO SPM/MOR/PPI tidak diikutsertakan.",
        ],
        [
            "Kriteria Depo Pengirim (Donor)",
            "Norm > 0 dan Stock > (133% × Norm).\nKuota Kirim = Stock - (133% × Norm).",
            "Depo Pengirim wajib memiliki stok berlebih di atas zona Blue (Light Brown, Brown, atau Dark Grey). Sistem mengunci batas aman sehingga setelah transfer, Depo Pengirim tetap menyisakan stok minimal 133% Norm.",
        ],
        [
            "Kriteria Depo Tujuan (Penerima)",
            "Prioritas 1: Black (Stock / Norm ≤ 1%).\nPrioritas 2: Green (1% < Stock / Norm < 33%).\nNet Need = max(0, Norm - Stock - GIT Transfer).",
            "Depo berstatus Black (stockout) didahulukan sebelum Green (kritis). Perhitungan kebutuhan otomatis mengurangi GIT Transfer yang sedang di jalan agar tidak terjadi double supply.",
        ],
        [
            "Tier 1: Wilayah yang Sama",
            "Wilayah Pengirim == Wilayah Tujuan (SKU sama, Depo berbeda).",
            "Sistem pertama-tama memasangkan donor dan penerima di dalam 1 Wilayah yang sama persis untuk meminimalkan jarak dan biaya transportasi.",
        ],
        [
            "Tier 2: Beda Wilayah (1 Provinsi / Regional)",
            "Regional Pengirim == Regional Tujuan (Jabodetabek / Jabar / Jateng / Jatim), dengan Wilayah berbeda.",
            "Jika kebutuhan penerima belum tertutup dari wilayahnya sendiri, sistem mencarikan donor dari wilayah tetangga dalam satu grup regional (misal 01-DKI ↔ 02-BANTEN ↔ 03-BODEBEK atau 11-JABAR SELATAN ↔ 13-JABAR UTARA).",
        ],
    ]
    _add_rows(logic_rows)
    ws.append([])

    _add_section_header(
        "3. CARA MEMBACA KOLOM DATA PADA TIAP SHEET AREA",
        ["Nama Kolom", "Format / Contoh Isi", "Cara Membaca & Tindakan Koor Wilayah"],
    )
    read_rows = [
        [
            "Tipe Wilayah",
            "Wilayah yang Sama / Beda Wilayah (1 Provinsi)",
            "Menunjukkan apakah transfer dilakukan internal dalam 1 wilayah atau lintas wilayah dalam 1 grup area. Prioritaskan eksekusi 'Wilayah yang Sama' terlebih dahulu.",
        ],
        [
            "Depo Pengirim & Stock Pengirim",
            "DP BANDUNG | Stock Pengirim: 1,250 KRT",
            "Depo yang wajib mengeluarkan barang. Angka Stock Pengirim menunjukkan stok fisik awal sesuai BPR. Jika 1 Depo Pengirim mengirim ke beberapa tujuan untuk SKU yang sama, total akumulasi kirimnya tetap dijaga tidak melebihi batas 133% Norm.",
        ],
        [
            "Status Pengirim",
            "DarkGrey → Blue",
            "Simulasi perubahan warna BPR Depo Pengirim sebelum dan sesudah barang dikirim. Panah '→ Blue' memastikan kondisi stok pengirim tetap aman di zona optimal.",
        ],
        [
            "Depo Tujuan & Stock Tujuan",
            "DP GARUT | Stock Tujuan: 0 KRT",
            "Depo penerima barang yang sedang mengalami stockout (Black) atau kritis (Green).",
        ],
        [
            "Status Tujuan",
            "Black → Red (atau Green → Yellow)",
            "Simulasi peningkatan ketahanan stok Depo Tujuan setelah menerima kiriman Suggest Interswitch.",
        ],
        [
            "Suggest Interswitch (KRT)",
            "240 KRT",
            "Jumlah karton yang direkomendasikan untuk ditransfer dari Depo Pengirim ke Depo Tujuan.",
        ],
        [
            "GIT Transfer Pengirim / Tujuan",
            "0 KRT / 150 KRT",
            "Menampilkan barang dalam perjalanan (Goods In Transit) saat BPR ditarik. Pastikan berkoordinasi dengan admin gudang bila ada DO baru yang terbit setelah jam tarik data BPR.",
        ],
    ]
    _add_rows(read_rows)
    ws.append([])

    _add_section_header(
        "4. KAMUS WARNA PHYSICAL BP (STOCK / NORM)",
        ["Warna BPR", "Rentang Rasio (Stock / Norm)", "Arti Kondisi Stok"],
    )
    bp_legend = [
        ("Black", "≤ 1%", "Stockout total / nyaris habis (Prioritas 1 penerima Interswitch)."),
        ("Green", "> 1% s/d < 33%", "Stok kritis / zona hijau BPR (Prioritas 2 penerima Interswitch)."),
        ("Yellow", "33% s/d < 66%", "Stok menengah (On Stock)."),
        ("Red", "66% s/d 100%", "Stok sehat mendekati target Norm (On Stock)."),
        ("Blue", "> 100% s/d < 133%", "Stok optimal / batas aman minimum yang disisakan Depo Pengirim."),
        ("LightBrown", "133% s/d < 167%", "Mulai excess (Kelebihan di atas 133% dapat didonorkan)."),
        ("Brown", "167% s/d 200%", "Overstock tinggi (Donor Interswitch)."),
        ("DarkGrey", "> 200%", "Overstock ekstrem > 2x Norm (Prioritas utama donor Interswitch)."),
    ]
    for c_key, rng_txt, meaning_txt in bp_legend:
        r_num = ws.max_row + 1
        disp_lbl = LABEL.get(c_key, c_key)
        ws.append([disp_lbl, rng_txt, meaning_txt])
        ws.row_dimensions[r_num].height = 21

        c1 = ws.cell(row=r_num, column=1)
        c1.fill = PatternFill("solid", fgColor=COLORS[c_key].lstrip("#"))
        c1.font = Font(bold=True, color=FONTS[c_key].lstrip("#"), sz=10)
        c1.alignment = Alignment(horizontal="center", vertical="center")
        c1.border = cell_border

        for c_i in [2, 3]:
            c = ws.cell(row=r_num, column=c_i)
            c.font = Font(bold=(c_i == 2), color="0F172A", sz=10)
            c.alignment = Alignment(vertical="center", wrap_text=True)
            c.border = cell_border


@st.cache_data(ttl=3600, show_spinner=False)
def build_batch_interswitch_multisheet_excel(
    file_id: str,
    fname: str,
    mod_time: str,
    bpr_date: str,
    _schema_v: str = SCHEMA_VERSION,
) -> bytes:
    """
    Menghasilkan 1 file Excel multi-sheet (Jabodetabek, Jabar, Jateng, Jatim + Panduan & Logic Suggest)
    khusus untuk lokasi DEPO UMUM dengan pencocokan eksak daftar Wilayah tiap area.
    """
    full_df, _, _ = load_bpr_file_by_id(file_id, fname, mod_time, _schema_v=_schema_v)
    full_df = ensure_bpr_schema(full_df)

    depo_umum_df = full_df[full_df["_loc_group"] == "DEPO UMUM"].copy()
    inter_umum = run_interswitch_2tier(depo_umum_df)

    if not inter_umum.empty:
        wil_pengirim_norm = inter_umum["Wilayah Pengirim"].map(normalize_wilayah_key)
        wil_tujuan_norm = inter_umum["Wilayah Tujuan"].map(normalize_wilayah_key)
    else:
        wil_pengirim_norm = pd.Series(dtype=str)
        wil_tujuan_norm = pd.Series(dtype=str)

    wb = openpyxl.Workbook()
    default_ws = wb.active

    area_stats_for_guide = []

    for idx_s, cfg in enumerate(BATCH_INTERSWITCH_SHEETS):
        ws = default_ws if idx_s == 0 else wb.create_sheet(title=cfg["sheet_name"])
        ws.title = cfg["sheet_name"]
        target_wil_set = {normalize_wilayah_key(w) for w in cfg["wilayah_list"]}

        if not inter_umum.empty:
            m_pengirim = wil_pengirim_norm.isin(target_wil_set)
            m_tujuan = wil_tujuan_norm.isin(target_wil_set)
            sub_inter = inter_umum[m_pengirim | m_tujuan].copy()
        else:
            sub_inter = pd.DataFrame()

        tot_rute = len(sub_inter)
        tot_krt = float(sub_inter["Suggest Interswitch"].sum()) if tot_rute > 0 else 0.0
        cnt_same = int((sub_inter["Tipe Wilayah"] == "Wilayah yang Sama").sum()) if tot_rute > 0 else 0
        cnt_prov = int((sub_inter["Tipe Wilayah"] == "Beda Wilayah (1 Provinsi)").sum()) if tot_rute > 0 else 0

        sub_hdr = (
            f"AREA: {cfg['sheet_name'].upper()} ({cfg['desc']}) • Lokasi: DEPO UMUM • "
            f"Tanggal BPR: {bpr_date} • {tot_rute:,} Rute ({tot_krt:,.0f} KRT) • "
            f"{cnt_same:,} Wilayah Sama, {cnt_prov:,} Beda Wilayah (1 Provinsi)"
        )
        _populate_interswitch_worksheet(
            ws,
            sub_hdr,
            sub_inter,
            f"Tidak ditemukan rekomendasi Interswitch DEPO UMUM untuk area {cfg['sheet_name']} ({cfg['desc']}) pada tanggal {bpr_date}.",
        )

        area_stats_for_guide.append([
            cfg["sheet_name"],
            cfg["desc"],
            f"{tot_rute:,} rute transfer ({tot_krt:,.0f} KRT) — {cnt_same:,} Wilayah yang Sama, {cnt_prov:,} Beda Wilayah (1 Provinsi)",
        ])

    ws_guide = wb.create_sheet(title="Panduan & Logic Suggest")
    _populate_interswitch_guide_sheet(ws_guide, bpr_date, area_stats_for_guide)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def format_interswitch_display_df(idf: pd.DataFrame) -> pd.DataFrame:
    """Format tabel Interswitch dengan kolom lengkap termasuk Norm & Stock Pengirim."""
    return pd.DataFrame({
        "Tipe Wilayah": idf["Tipe Wilayah"],
        "SKU": idf["SKU"],
        "SKU Name": idf["SKU Name"],
        "Wilayah Pengirim": idf["Wilayah Pengirim"],
        "Depo Pengirim": idf["Depo Pengirim"],
        "Norm Pengirim (KRT)": idf["Norm Pengirim"].map(lambda x: f"{x:,.0f}"),
        "Stock Pengirim (KRT)": idf["Stock Pengirim"].map(lambda x: f"{x:,.0f}"),
        "Status Pengirim": idf["senderBefore"] + " → " + idf["senderAfter"],
        "Wilayah Tujuan": idf["Wilayah Tujuan"],
        "Depo Tujuan": idf["Depo Tujuan"],
        "Status Tujuan": idf["receiverBefore"] + " → " + idf["receiverAfter"],
        "Suggest Interswitch (KRT)": idf["Suggest Interswitch"].map(lambda x: f"{x:,.0f}"),
        "Norm Tujuan (KRT)": idf["Norm Tujuan"].map(lambda x: f"{x:,.0f}"),
        "Stock Tujuan (KRT)": idf["Stock Tujuan"].map(lambda x: f"{x:,.0f}"),
        "GIT Transfer Tujuan (KRT)": idf["GIT Transfer Tujuan"].map(lambda x: f"{x:,.0f}"),
    })


# ==============================================================================
# 5. MODAL POP-UP TOP 10 + GENERATE INTERSWITCH (SAAT WARNA DIKLIK)
# ==============================================================================
@st.dialog("Top 10 Distribusi Lokasi", width="large")
def open_bpr_drilldown_popup(
    df_scope: pd.DataFrame,
    active_meta_info: dict | None,
    df_full_all: pd.DataFrame,
    active_color: str,
    scope_title: str,
    loc_groups: list,
    bpr_date: str,
):
    color_label = LABEL.get(active_color, active_color)
    loc_upper = scope_title.upper()
    is_disc = active_color == "Moss"

    sub_df = df_scope[
        (~df_scope["_excluded"])
        & (df_scope["_color"] == active_color)
        & (df_scope["_loc_group"].isin(loc_groups))
    ].copy()

    hdr1, hdr2, hdr3 = st.columns([3.3, 1.45, 1.1])
    with hdr1:
        st.markdown(f"### Top 10 {loc_upper} — Status `{color_label}` (`{bpr_date}`)")
        st.caption(
            f"Menampilkan Top 10 {loc_upper} dari persentase terbesar ke terkecil (% | Jumlah Titik). Klik nama {loc_upper} untuk detail atau klik **Generate Interswitch**."
        )
    with hdr2:
        if st.button("⚡ Generate Interswitch", type="primary", use_container_width=True, key="btn_popup_inter"):
            st.session_state.popup_show_inter = True
    with hdr3:
        if st.session_state.popup_dest is not None:
            if st.button(f"🔄 Reset {loc_upper}", use_container_width=True, key="btn_popup_reset"):
                st.session_state.popup_dest = None
                st.session_state.popup_chart_rev += 1

    if sub_df.empty:
        st.info(f"Tidak ditemukan data {loc_upper} untuk warna `{color_label}` pada filter saat ini.")
        return

    dest_counts = (
        sub_df.assign(_dest_clean=sub_df["Destination"].replace("", "(Blank)"))
        .groupby("_dest_clean", as_index=False)
        .size()
        .rename(columns={"_dest_clean": "Destination", "size": "Titik"})
        .sort_values(["Titik", "Destination"], ascending=[False, True])
        .reset_index(drop=True)
    )
    total_loc_pts = int(dest_counts["Titik"].sum())
    dest_counts["Pct"] = (dest_counts["Titik"] / total_loc_pts * 100.0) if total_loc_pts > 0 else 0.0
    dest_counts["LabelText"] = dest_counts.apply(
        lambda r: f"{r['Pct']:.1f}% | {int(r['Titik']):,}", axis=1
    )

    dest_counts = dest_counts.head(10).reset_index(drop=True)

    max_d = int(dest_counts["Titik"].max()) if not dest_counts.empty else 0
    bar_fill = COLORS.get(active_color, "#0284C7")
    bar_heights = max(250, len(dest_counts) * 33 + 45)

    selected_dest = st.session_state.popup_dest
    if selected_dest:
        bar_colors = [
            bar_fill if d == selected_dest else "rgba(148, 163, 184, 0.35)"
            for d in dest_counts["Destination"]
        ]
    else:
        bar_colors = [bar_fill] * len(dest_counts)

    fig_dest = go.Figure(
        data=[
            go.Bar(
                x=dest_counts["Titik"],
                y=dest_counts["Destination"],
                orientation="h",
                text=dest_counts["LabelText"],
                textposition="outside",
                cliponaxis=False,
                marker=dict(
                    color=bar_colors,
                    line=dict(color="rgba(128,128,128,0.5)", width=1),
                ),
                hovertemplate=f"<b>%{{y}}</b><br>Kontribusi {color_label}: %{{text}}<extra></extra>",
            )
        ]
    )
    fig_dest.update_layout(
        showlegend=False,
        margin=dict(t=10, b=10, l=10, r=95),
        height=bar_heights,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        xaxis=dict(
            range=[0, max_d * 1.30 if max_d > 0 else 10],
            showgrid=False,
            zeroline=False,
        ),
        yaxis=dict(
            autorange="reversed",
            showgrid=False,
        ),
    )

    dest_event = st.plotly_chart(
        fig_dest,
        use_container_width=True,
        key=f"popup_dest_bar_{loc_upper}_{active_color}_{st.session_state.popup_chart_rev}",
        on_select="rerun",
        selection_mode="points",
    )

    if dest_event and getattr(dest_event, "selection", None) and dest_event.selection.get("points"):
        pt = dest_event.selection["points"][0]
        clicked_y = pt.get("y")
        idx = pt.get("point_number")
        chosen_dest = None
        if clicked_y is not None and clicked_y in set(dest_counts["Destination"]):
            chosen_dest = str(clicked_y)
        elif idx is not None and 0 <= idx < len(dest_counts):
            chosen_dest = str(dest_counts.iloc[idx]["Destination"])

        if chosen_dest and chosen_dest != st.session_state.popup_dest:
            st.session_state.popup_dest = chosen_dest
            selected_dest = chosen_dest

    if st.session_state.popup_show_inter:
        st.divider()
        if active_meta_info is not None:
            all_inter = get_cached_interswitch(
                active_meta_info["id"],
                active_meta_info["name"],
                active_meta_info["modifiedTime"],
                _schema_v=SCHEMA_VERSION,
            )
        else:
            all_inter = run_interswitch_2tier(df_full_all)

        scope_plain = selected_dest if selected_dest else f"Top 10 {loc_upper}"

        if all_inter.empty:
            st.info(f"Tidak ditemukan rekomendasi transfer Depo-to-Depo untuk {scope_plain}")
        else:
            target_dests = {selected_dest} if selected_dest else set(dest_counts["Destination"])

            if active_color in ["Black", "Green"]:
                inter_sub = all_inter[all_inter["Depo Tujuan"].isin(target_dests)].copy()
            elif active_color in ["LightBrown", "Brown", "DarkGrey"]:
                inter_sub = all_inter[all_inter["Depo Pengirim"].isin(target_dests)].copy()
            else:
                inter_sub = all_inter[
                    all_inter["Depo Tujuan"].isin(target_dests)
                    | all_inter["Depo Pengirim"].isin(target_dests)
                ].copy()

            if inter_sub.empty:
                st.info(f"Tidak ditemukan rekomendasi transfer Depo-to-Depo untuk {scope_plain}")
            else:
                cnt_same = int((inter_sub["Tipe Wilayah"] == "Wilayah yang Sama").sum())
                cnt_prov = int((inter_sub["Tipe Wilayah"] == "Beda Wilayah (1 Provinsi)").sum())

                ih1, ih2 = st.columns([3.5, 1.3])
                with ih1:
                    st.markdown("**Rekomendasi Interswitch**")
                    st.caption(
                        f"**{len(inter_sub):,} rekomendasi** • **{cnt_same:,}** Wilayah yang Sama • **{cnt_prov:,}** Beda Wilayah (1 Provinsi)"
                    )
                with ih2:
                    st.download_button(
                        "📥 Export Interswitch",
                        data=build_interswitch_excel(inter_sub),
                        file_name=f"OT_Interswitch_{loc_upper}_{color_label}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key=f"dl_popup_inter_{loc_upper}_{active_color}_{selected_dest or 'top10'}",
                    )

                st.dataframe(
                    format_interswitch_display_df(inter_sub),
                    hide_index=True,
                    use_container_width=True,
                    height=300,
                )

    if selected_dest:
        st.divider()
        table_df = sub_df[sub_df["Destination"].replace("", "(Blank)") == selected_dest].copy()
        dest_slug = re.sub(r"[^a-zA-Z0-9]+", "_", selected_dest).strip("_")
        color_slug = re.sub(r"[^a-zA-Z0-9]+", "_", color_label).strip("_")
        file_out_name = f"OT_{loc_upper}_{color_slug}_{dest_slug}.xlsx"

        t_info, t_btn = st.columns([3.5, 1.3])
        with t_info:
            st.markdown(
                f"**Detail `{selected_dest}`** • **{len(table_df):,} baris** • Status **`{color_label}`**"
            )
        with t_btn:
            st.download_button(
                "📥 Export to Excel",
                data=build_category_excel(table_df),
                file_name=file_out_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
                disabled=table_df.empty,
                key=f"dl_popup_{dest_slug}_{color_slug}",
            )

        disp_popup = pd.DataFrame({
            "SKU": table_df["SKU_ID"],
            "SKU Name": table_df["SKU_Desc"],
            "Group Item": table_df["Group Item"],
            "Norm (KRT)": table_df["Norm"].map(lambda x: f"{x:,.0f}"),
            "Stock (KRT)": table_df["Stock"].map(lambda x: f"{x:,.0f}"),
            "Physical BP": "[PO]" if is_disc else table_df["_bp_pct"],
            "GIT Transfer (KRT)": table_df["GIT Transfer"].map(lambda x: f"{x:,.0f}"),
            "Location Type": table_df["Location_Type"],
            "Destination": table_df["Destination"],
        })
        styled_popup = style_bp_badge(disp_popup, "Physical BP", table_df["_color"])
        st.dataframe(styled_popup, hide_index=True, use_container_width=True, height=320)


# ==============================================================================
# 6. STATE MANAGEMENT & MUAT KATALOG TANGGAL PARQUET DARI GOOGLE DRIVE
# ==============================================================================
if "active_view" not in st.session_state:
    st.session_state.active_view = "Executive Summary"
if st.session_state.active_view not in MENU_ITEMS:
    st.session_state.active_view = "Executive Summary"
if "inter_df" not in st.session_state:
    st.session_state.inter_df = None
if "cat_show_inter" not in st.session_state:
    st.session_state.cat_show_inter = False
if "trend_export_payload" not in st.session_state:
    st.session_state.trend_export_payload = None
if "ai_exec_state" not in st.session_state:
    st.session_state.ai_exec_state = None
if "selected_bpr_date" not in st.session_state:
    st.session_state.selected_bpr_date = None
if "ms_lokasi" not in st.session_state:
    st.session_state.ms_lokasi = []
if "ms_wilayah" not in st.session_state:
    st.session_state.ms_wilayah = []
if "ms_depo" not in st.session_state:
    st.session_state.ms_depo = []
if "ms_kelompok" not in st.session_state:
    st.session_state.ms_kelompok = []
if "search_sku" not in st.session_state:
    st.session_state.search_sku = ""
if "trend_metric" not in st.session_state:
    st.session_state.trend_metric = "Komposisi BPR Color (%)"
if "trend_period" not in st.session_state:
    st.session_state.trend_period = "7 Hari"
if "upload_feedback" not in st.session_state:
    st.session_state.upload_feedback = None
if "upload_authorized" not in st.session_state:
    st.session_state.upload_authorized = False
if "uploader_nonce" not in st.session_state:
    st.session_state.uploader_nonce = 0
if "last_uploader_file_sig" not in st.session_state:
    st.session_state.last_uploader_file_sig = None
if "auto_slide_active" not in st.session_state:
    st.session_state.auto_slide_active = False
if "auto_slide_idx" not in st.session_state:
    st.session_state.auto_slide_idx = 0
if "auto_slide_just_started" not in st.session_state:
    st.session_state.auto_slide_just_started = False
if "browser_fs_action" not in st.session_state:
    st.session_state.browser_fs_action = None
if "popup_trigger" not in st.session_state:
    st.session_state.popup_trigger = False
if "popup_color" not in st.session_state:
    st.session_state.popup_color = None
if "popup_scope_title" not in st.session_state:
    st.session_state.popup_scope_title = None
if "popup_loc_groups" not in st.session_state:
    st.session_state.popup_loc_groups = []
if "popup_dest" not in st.session_state:
    st.session_state.popup_dest = None
if "popup_show_inter" not in st.session_state:
    st.session_state.popup_show_inter = False
if "bar_chart_rev" not in st.session_state:
    st.session_state.bar_chart_rev = 0
if "popup_chart_rev" not in st.session_state:
    st.session_state.popup_chart_rev = 0

drive_catalog = []
drive_error_msg = None
if st.session_state.active_view != "How To Use":
    try:
        folder_id = extract_folder_id(st.secrets["BPR_SOURCE_FOLDER_ID"])
        drive_catalog = list_bpr_parquet_catalog(folder_id, _schema_v=SCHEMA_VERSION)
    except Exception as e:
        drive_error_msg = str(e)

available_dates = [item["bpr_date"] for item in drive_catalog]

if available_dates:
    if st.session_state.selected_bpr_date not in available_dates:
        st.session_state.selected_bpr_date = available_dates[0]
else:
    st.session_state.selected_bpr_date = None

is_exec_view = st.session_state.active_view == "Executive Summary"
is_special_menu = st.session_state.active_view in [
    "Upload Data BPR", "Download Excel Tren BPR", "How To Use"
]
is_fullscreen_kiosk = is_exec_view and st.session_state.auto_slide_active

# Identifikasi metadata file aktif lebih awal agar tombol 1-klik Download Multi-Sheet di header Executive Summary langsung siap
active_meta_header = (
    next(
        (x for x in drive_catalog if x["bpr_date"] == st.session_state.selected_bpr_date),
        drive_catalog[0],
    )
    if (drive_catalog and st.session_state.selected_bpr_date and not is_special_menu)
    else None
)

# ==============================================================================
# 6B. OTOMATIS MODE FULL SCREEN (KIOSK / TV MODE) SAAT AUTO-SLIDE AKTIF
# ==============================================================================
if is_fullscreen_kiosk:
    st.markdown(
        """
        <style>
        [data-testid="stSidebar"],
        [data-testid="collapsedControl"],
        [data-testid="stSidebarCollapsedControl"],
        [data-testid="stHeader"],
        [data-testid="stToolbar"],
        [data-testid="stDecoration"],
        [data-testid="stStatusWidget"],
        #MainMenu,
        footer {
            display: none !important;
        }
        .block-container {
            padding-top: 0.85rem !important;
            padding-bottom: 0.75rem !important;
            padding-left: 1.5rem !important;
            padding-right: 1.5rem !important;
            max-width: 100% !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

if st.session_state.browser_fs_action == "enter":
    st.session_state.browser_fs_action = None
    components.html(
        """
        <script>
        try {
            const docEl = window.parent.document.documentElement;
            if (docEl && !window.parent.document.fullscreenElement) {
                if (docEl.requestFullscreen) {
                    docEl.requestFullscreen().catch(() => {});
                } else if (docEl.webkitRequestFullscreen) {
                    docEl.webkitRequestFullscreen();
                }
            }
        } catch (e) {}
        </script>
        """,
        height=0,
    )
elif st.session_state.browser_fs_action == "exit":
    st.session_state.browser_fs_action = None
    components.html(
        """
        <script>
        try {
            if (window.parent.document.fullscreenElement) {
                if (window.parent.document.exitFullscreen) {
                    window.parent.document.exitFullscreen().catch(() => {});
                } else if (window.parent.document.webkitExitFullscreen) {
                    window.parent.document.webkitExitFullscreen();
                }
            }
        } catch (e) {}
        </script>
        """,
        height=0,
    )

# ==============================================================================
# 7. SIDEBAR NAVIGASI (TERSEMBUNYI OTOMATIS SAAT FULL-SCREEN AUTO-SLIDE)
# ==============================================================================
if not is_fullscreen_kiosk:
    with st.sidebar:
        st.markdown(
            f"""
            <div style="display:flex; align-items:center; gap:12px; margin-bottom:4px;">
                <img src="{OT_LOGO_URL}" alt="OT Logo" style="height:46px; width:auto; object-fit:contain; border-radius:7px; background:rgba(255,255,255,0.95); padding:2px 5px; box-shadow:0 1px 3px rgba(0,0,0,0.12);" />
                <div>
                    <div style="font-size:1.08rem; font-weight:700; line-height:1.15; color:var(--text-color);">OT REPLENISHMENT</div>
                    <div style="font-size:0.76rem; opacity:0.8; color:var(--text-color);">UPA Inventory Intelligence</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.divider()

        selected_menu = st.radio(
            "Navigasi Menu",
            MENU_ITEMS,
            index=MENU_ITEMS.index(st.session_state.active_view),
            label_visibility="collapsed",
        )

        if selected_menu != st.session_state.active_view:
            st.session_state.active_view = selected_menu
            st.session_state.popup_trigger = False
            st.session_state.popup_dest = None
            st.session_state.popup_show_inter = False
            st.session_state.cat_show_inter = False
            if selected_menu != "Executive Summary":
                st.session_state.auto_slide_active = False
            st.rerun()

# ==============================================================================
# 8. HEADER UTAMA + DOWNLOAD BATCH INTERSWITCH (4 AREA) + AUTO-SLIDE + RESET
# ==============================================================================
if is_fullscreen_kiosk:
    col_title, col_slide = st.columns([4.8, 1.3])
    col_batch_inter = None
    col_reset = None
elif is_exec_view:
    col_title, col_batch_inter, col_slide, col_reset = st.columns([3.35, 1.65, 1.05, 0.95])
else:
    col_title, col_reset = st.columns([5.2, 1.0])
    col_batch_inter = None
    col_slide = None

with col_title:
    date_badge = (
        f" • Tanggal BPR: <b>{st.session_state.selected_bpr_date}</b>"
        if (st.session_state.selected_bpr_date and not is_special_menu)
        else ""
    )
    render_page_header_with_logo(
        st.session_state.active_view,
        f"BPR Inventory Intelligence & Replenishment{date_badge}",
    )

if col_batch_inter is not None:
    with col_batch_inter:
        batch_xlsx_bytes = b""
        if active_meta_header is not None:
            try:
                batch_xlsx_bytes = build_batch_interswitch_multisheet_excel(
                    active_meta_header["id"],
                    active_meta_header["name"],
                    active_meta_header["modifiedTime"],
                    active_meta_header["bpr_date"],
                    _schema_v=SCHEMA_VERSION,
                )
            except Exception:
                batch_xlsx_bytes = b""

        st.download_button(
            "📥 Suggest Interswitch",
            data=batch_xlsx_bytes,
            file_name=f"OT_Suggest_Interswitch_DEPO_UMUM_{st.session_state.selected_bpr_date or 'BPR'}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
            disabled=(len(batch_xlsx_bytes) == 0),
            help="Download Excel Multi-Sheet DEPO UMUM: 1) Jabodetabek (01-DKI, 02-BANTEN, 03-BODEBEK), 2) Jabar, 3) Jateng, 4) Jatim, 5) Panduan & Logic Suggest",
        )

if col_slide is not None:
    with col_slide:
        slide_btn_label = "⏹️ Exit Full Screen" if st.session_state.auto_slide_active else "▶️ Auto-Slide"
        if st.button(
            slide_btn_label,
            type="primary" if st.session_state.auto_slide_active else "secondary",
            use_container_width=True,
            help="Mode Full Screen otomatis: ALL → LDC → DEPO UMUM → DEPO SPM → AGEN UMUM",
        ):
            st.session_state.auto_slide_active = not st.session_state.auto_slide_active
            if st.session_state.auto_slide_active:
                st.session_state.auto_slide_idx = 0
                st.session_state.auto_slide_just_started = True
                st.session_state.browser_fs_action = "enter"
                st.session_state.ms_lokasi = []
                st.session_state.ms_wilayah = []
                st.session_state.ms_depo = []
                st.session_state.ms_kelompok = []
                st.session_state.search_sku = ""
            else:
                st.session_state.browser_fs_action = "exit"
            st.rerun()

if col_reset is not None and not is_special_menu:
    with col_reset:
        if st.button("Reset Filter", use_container_width=True):
            if st.session_state.auto_slide_active:
                st.session_state.browser_fs_action = "exit"
            st.session_state.auto_slide_active = False
            st.session_state.popup_trigger = False
            st.session_state.popup_dest = None
            st.session_state.popup_show_inter = False
            st.session_state.cat_show_inter = False
            st.session_state.ai_exec_state = None
            st.session_state.ms_lokasi = []
            st.session_state.ms_wilayah = []
            st.session_state.ms_depo = []
            st.session_state.ms_kelompok = []
            st.session_state.search_sku = ""
            st.session_state.inter_df = None
            if available_dates:
                st.session_state.selected_bpr_date = available_dates[0]
            st.rerun()

# ==============================================================================
# 9. MENU KHUSUS 1: UPLOAD DATA BPR (DENGAN OTORISASI + PAGAR ANTI-DUPLIKAT)
# ==============================================================================
if st.session_state.active_view == "Upload Data BPR":
    with st.container(border=True):
        if not st.session_state.upload_authorized:
            st.markdown("### 🔒 Otorisasi Upload Data BPR")
            st.caption("Masukkan password otorisasi untuk mengakses fitur upload dan konversi file Excel BPR ke Google Drive.")
            auth_c1, auth_c2 = st.columns([2.5, 1])
            with auth_c1:
                pwd_input = st.text_input(
                    "Password Otorisasi",
                    type="password",
                    placeholder="Masukkan password upload...",
                    label_visibility="collapsed",
                    key="upload_pwd_input",
                )
            with auth_c2:
                if st.button("🔓 Buka Akses Upload", type="primary", use_container_width=True):
                    if pwd_input.strip() == get_expected_upload_password():
                        st.session_state.upload_authorized = True
                        st.session_state.upload_feedback = None
                        st.rerun()
                    else:
                        st.session_state.upload_feedback = (
                            "error",
                            "Password otorisasi upload salah. Silakan coba lagi.",
                        )
        else:
            uh1, uh2 = st.columns([4.2, 1])
            with uh1:
                st.markdown("### 📤 Upload & Konversi File Excel BPR (.xlsx / .xls)")
                st.caption(
                    "Dilengkapi **Pagar Anti-Duplikat**: mendeteksi otomatis jika file yang sama sudah pernah di-upload atau memiliki tanggal BPR yang sama."
                )
            with uh2:
                if st.button("🔒 Kunci Akses", use_container_width=True):
                    st.session_state.upload_authorized = False
                    st.rerun()

            uploaded_excel = st.file_uploader(
                "Pilih atau drag file Excel BPR ke sini",
                type=["xlsx", "xls"],
                label_visibility="collapsed",
                key=f"bpr_excel_uploader_{st.session_state.uploader_nonce}",
            )

            can_submit_upload = True
            is_exact_duplicate = False
            need_overwrite_confirm = False
            overwrite_checked = False
            inspected_info = None

            if uploaded_excel is not None:
                curr_file_sig = (uploaded_excel.name, uploaded_excel.size)
                if st.session_state.last_uploader_file_sig != curr_file_sig:
                    st.session_state.last_uploader_file_sig = curr_file_sig
                    st.session_state.upload_feedback = None

                inspected_info = inspect_uploaded_excel_cached(
                    uploaded_excel.getvalue(), uploaded_excel.name, _schema_v=SCHEMA_VERSION
                )
                if not inspected_info.get("ok"):
                    can_submit_upload = False
                    st.error(f"File Excel tidak valid: {inspected_info.get('error')}")
                else:
                    cand_date = inspected_info["bpr_date"]
                    cand_hash = inspected_info["sha256"]
                    cand_rows = inspected_info["row_count"]
                    cand_dups = inspected_info["dup_removed"]

                    dup_note = (
                        f" • **{cand_dups:,} baris duplikat internal otomatis dibersihkan**"
                        if cand_dups > 0
                        else ""
                    )
                    st.info(
                        f"📄 Pratinjau File: Tanggal BPR **`{cand_date}`** • **{cand_rows:,} baris unik** (Sheet: `{inspected_info['sheet']}`){dup_note}."
                    )

                    existing_item = next(
                        (item for item in drive_catalog if item["bpr_date"] == cand_date),
                        None,
                    )
                    if existing_item is not None:
                        existing_hash = existing_item.get("sha256", "")
                        if not existing_hash:
                            try:
                                ex_df, _, _ = load_bpr_file_by_id(
                                    existing_item["id"],
                                    existing_item["name"],
                                    existing_item["modifiedTime"],
                                    _schema_v=SCHEMA_VERSION,
                                )
                                existing_hash = compute_bpr_content_fingerprint(ex_df)
                            except Exception:
                                existing_hash = ""

                        if existing_hash and existing_hash == cand_hash:
                            is_exact_duplicate = True
                            can_submit_upload = False
                            st.error(
                                f"🛡️ **Anti-Duplikat Aktif:** File ini memiliki isi data yang **100% identik** dengan **`{existing_item['name']}`** (Tanggal BPR `{cand_date}`) yang sudah tersimpan di Google Drive. Upload diblokir agar tidak terjadi data ganda."
                            )
                        else:
                            need_overwrite_confirm = True
                            st.warning(
                                f"⚠️ **Peringatan Tanggal Sudah Ada:** Data untuk tanggal **`{cand_date}`** sudah tersimpan di Google Drive (**`{existing_item['name']}`**), namun terdapat perbedaan isi data."
                            )
                            overwrite_checked = st.checkbox(
                                f"Saya konfirmasi untuk menimpa (overwrite) data tanggal {cand_date} di Google Drive dengan file baru ini",
                                key=f"confirm_overwrite_{cand_date}_{cand_hash[:8]}",
                            )
                            can_submit_upload = overwrite_checked
            else:
                st.session_state.last_uploader_file_sig = None

            if st.button(
                "🚀 Upload dan Convert File Excel",
                type="primary",
                disabled=(uploaded_excel is not None and not can_submit_upload),
            ):
                if uploaded_excel is None:
                    st.session_state.upload_feedback = (
                        "warning",
                        "Silakan pilih atau drag file Excel (.xlsx / .xls) terlebih dahulu sebelum menekan tombol **Upload dan Convert File Excel**.",
                    )
                elif is_exact_duplicate:
                    st.session_state.upload_feedback = (
                        "error",
                        "Upload dibatalkan karena file ini 100% duplikat dengan data yang sudah ada di Google Drive.",
                    )
                elif need_overwrite_confirm and not overwrite_checked:
                    st.session_state.upload_feedback = (
                        "warning",
                        "Silakan centang kotak konfirmasi overwrite terlebih dahulu.",
                    )
                else:
                    with st.spinner("Membaca Excel, membersihkan duplikat, mengonversi ke Parquet, dan menyimpan ke Google Drive..."):
                        try:
                            folder_id = extract_folder_id(st.secrets["BPR_SOURCE_FOLDER_ID"])
                            buf_xl = io.BytesIO(uploaded_excel.getvalue())
                            raw_xl_df, sheet_xl = parse_excel_or_csv_buffer(buf_xl, uploaded_excel.name)
                            clean_xl_df = standardize_bpr_dataframe(raw_xl_df)
                            dup_cleaned = int(clean_xl_df.attrs.get("dup_rows_removed", 0))
                            bpr_date_str = extract_bpr_date_label(
                                clean_xl_df, fallback_filename=uploaded_excel.name
                            )
                            clean_xl_df["BPRDate"] = np.where(
                                clean_xl_df["BPRDate"].astype(str).str.strip() == "",
                                bpr_date_str,
                                clean_xl_df["BPRDate"],
                            )
                            content_sha = compute_bpr_content_fingerprint(clean_xl_df)
                            pq_name = f"BPR_ALL _{bpr_date_str}.parquet"
                            pq_bytes = convert_df_to_parquet_bytes(clean_xl_df)

                            save_status = upload_parquet_to_drive(
                                folder_id, bpr_date_str, pq_name, pq_bytes, content_sha
                            )
                            list_bpr_parquet_catalog.clear()
                            load_bpr_file_by_id.clear()
                            build_trend_df.clear()
                            get_cached_interswitch.clear()
                            build_batch_interswitch_multisheet_excel.clear()
                            inspect_uploaded_excel_cached.clear()

                            fresh_catalog = list_bpr_parquet_catalog(folder_id, _schema_v=SCHEMA_VERSION)
                            latest_file_date = fresh_catalog[0]["bpr_date"] if fresh_catalog else bpr_date_str
                            st.session_state.selected_bpr_date = latest_file_date
                            st.session_state.inter_df = None
                            st.session_state.cat_show_inter = False
                            st.session_state.trend_export_payload = None
                            st.session_state.ai_exec_state = None
                            st.session_state.uploader_nonce += 1
                            st.session_state.last_uploader_file_sig = None

                            dup_msg = f" ({dup_cleaned:,} baris duplikat dibersihkan)" if dup_cleaned > 0 else ""
                            st.session_state.upload_feedback = (
                                "success",
                                f"File **`{uploaded_excel.name}`** ({len(clean_xl_df):,} baris unik{dup_msg}, Sheet: `{sheet_xl}`) berhasil dikonversi menjadi **`{pq_name}`** dan **{save_status}**. Tanggal Analisis aktif: **`{latest_file_date}`**.",
                            )
                            st.rerun()
                        except Exception as conv_err:
                            st.session_state.upload_feedback = (
                                "error",
                                f"Gagal upload & convert file Excel: {conv_err}",
                            )

        if st.session_state.upload_feedback is not None:
            fb_type, fb_msg = st.session_state.upload_feedback
            if fb_type == "success":
                st.success(fb_msg)
            elif fb_type == "warning":
                st.warning(fb_msg)
            else:
                st.error(fb_msg)

    with st.container(border=True):
        st.markdown("**📂 Arsip File Parquet BPR di Google Drive (Urut Tanggal Nama File • Unik Per Tanggal)**")
        if drive_error_msg is not None:
            st.warning(f"Koneksi Google Drive belum memuat file: {drive_error_msg}")
        elif not drive_catalog:
            st.info("Belum ada file Parquet BPR di folder Google Drive.")
        else:
            cat_table = pd.DataFrame([
                {
                    "Tanggal BPR (Nama File)": item["bpr_date"],
                    "Nama File": item["name"],
                    "Last Modified": item["modifiedTime"][:19].replace("T", " "),
                }
                for item in drive_catalog
            ])
            st.dataframe(cat_table, hide_index=True, use_container_width=True, height=340)

# ==============================================================================
# 10. MENU KHUSUS 2: DOWNLOAD EXCEL TREN BPR (LAZY LOAD VIA SUBMIT & EXPORT)
# ==============================================================================
elif st.session_state.active_view == "Download Excel Tren BPR":
    with st.container(border=True):
        st.markdown("**Filter Export Tren BPR Multi-Tanggal**")
        st.caption(
            "Pilih rentang tanggal dan filter produk/lokasi, lalu klik **Submit & Export** untuk menarik data multi-tanggal dan menyiapkan file Excel."
        )

        if drive_error_msg is not None:
            st.warning(f"Koneksi Google Drive belum memuat file: {drive_error_msg}")
        elif not available_dates:
            st.info("Belum ada file Parquet BPR di Google Drive. Silakan upload melalui menu **Upload Data BPR**.")
        else:
            asc_dates = sorted(available_dates)
            default_start_idx = max(0, len(asc_dates) - 7)

            r1_c1, r1_c2, r1_c3 = st.columns([1.1, 1.1, 1.8])
            with r1_c1:
                tr_start_date = st.selectbox(
                    "📅 Start Date",
                    options=asc_dates,
                    index=default_start_idx,
                    key="tr_exp_start",
                )
            with r1_c2:
                valid_end_dates = [d for d in asc_dates if d >= tr_start_date]
                tr_end_date = st.selectbox(
                    "📅 End Date",
                    options=valid_end_dates,
                    index=len(valid_end_dates) - 1,
                    key="tr_exp_end",
                )
            with r1_c3:
                tr_sku_search = st.text_input(
                    "🔍 Kode Item (SKU_ID)",
                    placeholder="Cari SKU_ID (pisahkan koma jika >1)...",
                    key="tr_exp_sku",
                )

            ref_meta = next(
                (x for x in drive_catalog if x["bpr_date"] == tr_end_date),
                drive_catalog[0],
            )
            try:
                ref_df, _, _ = load_bpr_file_by_id(
                    ref_meta["id"], ref_meta["name"], ref_meta["modifiedTime"], _schema_v=SCHEMA_VERSION
                )
                ref_df = ensure_bpr_schema(ref_df)
            except Exception:
                ref_df = create_empty_bpr_df()

            r2_c1, r2_c2, r2_c3, r2_c4 = st.columns(4)

            wil_opts_tr = (
                sorted([w for w in ref_df["Wilayah"].unique() if str(w).strip() != ""])
                if not ref_df.empty
                else []
            )
            with r2_c1:
                tr_wilayah = st.multiselect(
                    "🗺️ Wilayah",
                    options=wil_opts_tr,
                    placeholder="Semua Wilayah",
                    key="tr_exp_wil",
                )
            sub_ref = ref_df[ref_df["Wilayah"].isin(tr_wilayah)] if (not ref_df.empty and tr_wilayah) else ref_df

            depo_opts_tr = (
                sorted([d for d in sub_ref["Destination"].unique() if str(d).strip() != ""])
                if not sub_ref.empty
                else []
            )
            with r2_c2:
                tr_depo = st.multiselect(
                    "🏢 Depo",
                    options=depo_opts_tr,
                    placeholder="Semua Depo",
                    key="tr_exp_depo",
                )
            sub_ref = sub_ref[sub_ref["Destination"].isin(tr_depo)] if (not sub_ref.empty and tr_depo) else sub_ref

            kel_opts_tr = (
                sorted([k for k in sub_ref["Kelompok Item"].unique() if str(k).strip() != ""])
                if (not sub_ref.empty and "Kelompok Item" in sub_ref.columns)
                else []
            )
            with r2_c3:
                tr_kelompok = st.multiselect(
                    "📦 Kelompok Item",
                    options=kel_opts_tr,
                    placeholder="Semua Kelompok Item",
                    key="tr_exp_kel",
                )
            sub_ref = (
                sub_ref[sub_ref["Kelompok Item"].isin(tr_kelompok)]
                if (not sub_ref.empty and tr_kelompok)
                else sub_ref
            )

            grp_opts_tr = (
                sorted([g for g in sub_ref["Group Item"].unique() if str(g).strip() != ""])
                if not sub_ref.empty
                else []
            )
            with r2_c4:
                tr_group = st.multiselect(
                    "🏷️ Group Item",
                    options=grp_opts_tr,
                    placeholder="Semua Group Item",
                    key="tr_exp_grp",
                )

            seen_dates = set()
            selected_catalog = []
            for item in sorted(drive_catalog, key=lambda x: x["bpr_date"]):
                d_val = item["bpr_date"]
                if tr_start_date <= d_val <= tr_end_date and d_val not in seen_dates:
                    seen_dates.add(d_val)
                    selected_catalog.append(item)

            act_c1, act_c2 = st.columns([3.8, 1.3])
            with act_c1:
                st.caption(
                    f"Rentang dipilih: **`{tr_start_date}`** s/d **`{tr_end_date}`** (**{len(selected_catalog)} hari**). Data baru akan ditarik setelah tombol **Submit & Export** diklik."
                )
            with act_c2:
                submit_clicked = st.button(
                    "🚀 Submit & Export",
                    type="primary",
                    use_container_width=True,
                )

            if submit_clicked:
                with st.spinner(
                    f"Menarik dan menyusun data tren {len(selected_catalog)} hari ({tr_start_date} s/d {tr_end_date})..."
                ):
                    frames = []
                    for item in selected_catalog:
                        try:
                            d_part, _, _ = load_bpr_file_by_id(
                                item["id"], item["name"], item["modifiedTime"], _schema_v=SCHEMA_VERSION
                            )
                            d_part = ensure_bpr_schema(d_part)
                            if d_part.empty:
                                continue

                            if tr_wilayah:
                                d_part = d_part[d_part["Wilayah"].isin(tr_wilayah)]
                            if tr_depo:
                                d_part = d_part[d_part["Destination"].isin(tr_depo)]
                            if tr_kelompok:
                                d_part = d_part[d_part["Kelompok Item"].isin(tr_kelompok)]
                            if tr_group:
                                d_part = d_part[d_part["Group Item"].isin(tr_group)]
                            if str(tr_sku_search or "").strip():
                                d_part = d_part[match_sku_search(d_part["SKU_ID"], tr_sku_search)]

                            d_part = d_part[~d_part["_excluded"]]
                            if not d_part.empty:
                                frames.append(d_part)
                        except Exception:
                            continue

                    export_trend_df = (
                        pd.concat(frames, ignore_index=True) if frames else create_empty_bpr_df()
                    )

                    if export_trend_df.empty:
                        st.session_state.trend_export_payload = {
                            "empty": True,
                            "start_d": tr_start_date,
                            "end_d": tr_end_date,
                            "days": len(selected_catalog),
                        }
                    else:
                        preview_10 = export_trend_df.head(10).copy()
                        disp_prev = pd.DataFrame({
                            "Tanggal BPR": preview_10["BPRDate"],
                            "SKU": preview_10["SKU_ID"],
                            "SKU Name": preview_10["SKU_Desc"],
                            "Kelompok Item": preview_10["Kelompok Item"],
                            "Group Item": preview_10["Group Item"],
                            "Wilayah": preview_10["Wilayah"],
                            "Destination": preview_10["Destination"],
                            "Norm (KRT)": preview_10["Norm"].map(lambda x: f"{x:,.0f}"),
                            "Stock (KRT)": preview_10["Stock"].map(lambda x: f"{x:,.0f}"),
                            "Physical BP": preview_10["_bp_pct"],
                            "GIT Transfer": preview_10["GIT Transfer"].map(lambda x: f"{x:,.0f}"),
                        })
                        xlsx_bytes = build_trend_export_excel(export_trend_df)
                        st.session_state.trend_export_payload = {
                            "empty": False,
                            "start_d": tr_start_date,
                            "end_d": tr_end_date,
                            "days": len(selected_catalog),
                            "total_rows": len(export_trend_df),
                            "preview_df": disp_prev,
                            "preview_colors": preview_10["_color"].reset_index(drop=True),
                            "xlsx_bytes": xlsx_bytes,
                            "file_name": f"OT_Trend_BPR_{tr_start_date}_sd_{tr_end_date}.xlsx",
                        }

            payload = st.session_state.trend_export_payload
            if payload is None:
                st.info("Klik tombol **Submit & Export** di atas untuk menarik data tren dan menampilkan preview 10 baris.")
            elif payload.get("empty"):
                st.warning(
                    f"Tidak ditemukan data yang cocok pada rentang `{payload['start_d']}` s/d `{payload['end_d']}` dengan kombinasi filter tersebut."
                )
            else:
                st.divider()
                p_info, p_btn = st.columns([3.8, 1.3])
                with p_info:
                    st.success(
                        f"Data siap diunduh! Total: **{payload['total_rows']:,} baris** dari **{payload['days']} hari** (`{payload['start_d']}` s/d `{payload['end_d']}`) • Menampilkan **Preview 10 Baris Pertama**:"
                    )
                with p_btn:
                    st.download_button(
                        "📥 Download File Excel",
                        data=payload["xlsx_bytes"],
                        file_name=payload["file_name"],
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True,
                    )

                styled_prev = style_bp_badge(
                    payload["preview_df"], "Physical BP", payload["preview_colors"]
                )
                st.dataframe(styled_prev, hide_index=True, use_container_width=True)

# ==============================================================================
# 10B. MENU KHUSUS 3: HOW TO USE (PANDUAN PENGGUNAAN, KAMUS WARNA & STUDI KASUS)
# ==============================================================================
elif st.session_state.active_view == "How To Use":
    tab_nav, tab_color, tab_cases = st.tabs([
        "🧭 1. Panduan Navigasi & Fitur",
        "🎨 2. Kamus Warna BPR & Rumus",
        "💡 3. Studi Kasus Operasional (5 Case)",
    ])

    with tab_nav:
        with st.container(border=True):
            st.markdown("### Alur Kerja Cepat (3 Langkah)")
            g1, g2, g3 = st.columns(3)
            with g1:
                st.info(
                    "**1️⃣ Pilih Tanggal & Scope Area**\n\n"
                    "Buka **Executive Summary**, pilih **Tanggal Analisis** (otomatis menampilkan tanggal BPR terbaru), lalu saring **Lokasi**, **Wilayah**, **Depo**, **Kelompok Item**, atau **Kode Item**."
                )
            with g2:
                st.info(
                    "**2️⃣ Baca KPI, Tren & Klik Grafik**\n\n"
                    "Cek angka **Availability (%)** dan arah grafik **Trend BPR**. Klik batang warna tertentu (misal **Black** atau **Dark Grey**) untuk memunculkan **Pop-up Top 10 Lokasi**."
                )
            with g3:
                st.info(
                    "**3️⃣ Eksekusi Interswitch / Export**\n\n"
                    "Gunakan **📥 Suggest Interswitch** di header *Executive Summary* untuk mengunduh Excel Multi-Sheet 4 Area (DEPO UMUM), atau **✨ Generate AI Summary** untuk ringkasan otomatis."
                )

        with st.container(border=True):
            st.markdown("### Penjelasan Panel & Menu")
            st.markdown(
                """
                * **Global Cross-Filter (Berlaku Lintas Menu):** Filter yang dipilih di bagian atas akan otomatis terbawa saat berpindah dari *Executive Summary* ke menu kategori (*Shortage Stock*, *On Stock*, *Excess Stock*, dll.). Klik tombol **Reset Filter** di pojok kanan atas untuk mengembalikan ke tampilan nasional.
                  * **8 Klasifikasi Lokasi:** `LDC` (LDC, LDC-KP, LDC-LP), `LDC PPI`, `DEPO SPM` (Wilayah mengandung kode `90`), `MOR` (`MOR-MOR`), `PPI` (`EPPI01` / `ECOMMERCE PPI`), `DEPO UMUM`, `IA` (`MT`), dan `AGEN UMUM`.
                  * **Pencarian Multi-SKU:** Pada kolom **Kode Item (SKU_ID)**, Anda dapat mengetik sebagian kode maupun beberapa kode sekaligus dipisahkan tanda koma (contoh: `7452, 7481, 8102`).
                * **📥 Suggest Interswitch (Batch Multi-Sheet DEPO UMUM):** Tombol 1-klik di pojok kanan atas *Executive Summary* untuk mengunduh 1 file Excel berisi 4 sheet area khusus **DEPO UMUM** (`Jabodetabek`: `01-DKI, 02-BANTEN, 03-BODEBEK`; `Jabar`: `11-JABAR SELATAN, 13-JABAR UTARA, 15-JABAR TENGAH`; `Jateng`: `21-JATENG UTARA, 22-JATENG BARAT, 23-JATENG SELATAN`; `Jatim`: `31-JATIM UTARA, 32-JATIM TENGAH, 33-JATIM SELATAN`) + 1 sheet `Panduan & Logic Suggest`.
                * **4 Kartu KPI Utama:** Menampilkan jumlah **Unique SKU**, serta total **Norm (KRT)**, **Stock (KRT)**, **GIT Transfer (KRT)**, dan **Availability (%)** untuk gabungan *LDC + Depo + Agen*, khusus *LDC*, dan khusus *DEPO Umum & SPM*.
                * **Trend BPR (7 Hari & 30 Hari MTD):** Memantau pergerakan historis hingga Tanggal Analisis yang dipilih. Metrik dapat diganti antara **Komposisi BPR Color (%)**, **Stock**, **Norm**, dan **Availability Stock**.
                * **Top 10 Depo & Agen Under / Over Availability:** Menampilkan peringkat 10 Depo & Agen dengan rasio *Availability Stock* (`Total Stock / Total Norm`) terendah (`< 100%`) dan tertinggi (`> 100%`).
                * **✨ AI Executive Summary & Rekomendasi:** Menghasilkan 4 poin ringkasan dan prioritas tindakan berbasis AI yang 100% dinamis mengikuti filter aktif.
                * **▶️ Auto-Slide (Mode TV / Monitor Briefing):** Masuk ke tampilan layar penuh (*Full Screen*) yang memutar otomatis tampilan `ALL → LDC → DEPO UMUM → DEPO SPM → AGEN UMUM` setiap 20 detik, menampilkan KPI, Trend BPR, BPR Color, serta grafik Top 10 Depo & Agen Under & Over Availability dalam satu layar penuh.
                * **Download Excel Tren BPR:** Menarik gabungan data historis multi-tanggal ke dalam 1 file `.xlsx` ber-styling. Klik **🚀 Submit & Export** untuk memproses penarikan data sesuai rentang tanggal yang dipilih.
                * **Upload Data BPR:** Khusus admin (dilindungi password) untuk mengunggah file Excel BPR harian dan mengonversinya otomatis menjadi file Parquet di Google Drive dengan **pagar anti-duplikat**.
                """
            )

    with tab_color:
        with st.container(border=True):
            st.markdown("### Standar Warna Physical BP (`Stock / Norm`)")
            st.caption(
                "Catatan Sistem: Baris dengan kondisi **Norm = 0 dan Stock = 0** otomatis dikecualikan dari perhitungan grafik & tabel agar tidak mendistorsi persentase."
            )

            color_defs = [
                ("Black", "≤ 1%", "Shortage Stock", "Stockout total / nyaris habis. Prioritas tertinggi pengisian stok (Interswitch / DO)."),
                ("Green", "> 1% – < 33%", "Shortage Stock", "Stok kritis (zona hijau BPR). Segera siapkan replenishment sebelum jatuh ke Black."),
                ("Yellow", "33% – < 66%", "On Stock", "Stok menengah, aman untuk operasional jangka pendek namun perlu dipantau."),
                ("Red", "66% – 100%", "On Stock", "Stok sehat dan mendekati target Norm ideal."),
                ("Blue", "> 100% – < 133%", "On Stock", "Stok optimal sedikit di atas Norm (batas aman penyangga donor Interswitch)."),
                ("LightBrown", "133% – < 167%", "Excess Stock", "Mulai berlebih. Kelebihan di atas 133% Norm dapat didonorkan lewat Interswitch."),
                ("Brown", "167% – 200%", "Excess Stock", "Overstock tinggi. Tahan pengiriman baru dan prioritaskan distribusi keluar."),
                ("DarkGrey", "> 200%", "Excess Stock", "Overstock ekstrem (>2x Norm). Evaluasi alokasi dan cek potensi slow-moving."),
                ("Tosca", "Norm = 0, Stock > 0", "Undefined Stock", "Ada fisik stok di gudang tetapi nilai Norm belum diset / 0."),
                ("Moss", "Label [PO] pada Nama SKU", "Discontinuing Stock", "Produk Phase-Out ([PO]). Dihitung berdasarkan total fisik stok tanpa rasio Norm."),
            ]

            rows_html = []
            for c_key, rng_txt, menu_grp, desc_txt in color_defs:
                disp_name = LABEL.get(c_key, c_key)
                bg_hex = COLORS[c_key]
                fg_hex = FONTS[c_key]
                badge_html = (
                    f"<span style='background:{bg_hex}; color:{fg_hex}; font-weight:700; "
                    f"padding:3px 10px; border-radius:6px; display:inline-block; min-width:105px; text-align:center;'>"
                    f"{disp_name}</span>"
                )
                rows_html.append(
                    f"<tr>"
                    f"<td>{badge_html}</td>"
                    f"<td><b>{rng_txt}</b></td>"
                    f"<td>{menu_grp}</td>"
                    f"<td>{desc_txt}</td>"
                    f"</tr>"
                )

            table_html = f"""
            <table class="guide-table">
                <thead>
                    <tr>
                        <th style="width:15%;">Warna BPR</th>
                        <th style="width:18%;">Range Physical BP</th>
                        <th style="width:18%;">Kategori Menu</th>
                        <th style="width:49%;">Arti Operasional & Tindak Lanjut</th>
                    </tr>
                </thead>
                <tbody>
                    {''.join(rows_html)}
                </tbody>
            </table>
            """
            st.markdown(table_html, unsafe_allow_html=True)

        with st.container(border=True):
            st.markdown("### Rumus Metrik Utama di Dashboard")
            f1, f2 = st.columns(2)
            with f1:
                st.markdown(
                    """
                    * **Availability Stock (%):**
                      $$\\text{Availability} = \\frac{\\text{Total Stock}}{\\text{Total Norm}} \\times 100\\%$$
                    * **Qty Shortage / Net Gap (KRT):**
                      $$\\text{Qty Shortage} = \\max(0,\\; \\text{Norm} - \\text{Stock} - \\text{GIT Transfer})$$
                      *(Memperhitungkan barang yang sudah dalam perjalanan agar tidak terjadi double order).*
                    """
                )
            with f2:
                st.markdown(
                    """
                    * **Qty Excess (KRT):**
                      $$\\text{Qty Excess} = \\max(0,\\; \\text{Stock} - \\text{Norm})$$
                    * **Kuota Donor Interswitch (Depo-to-Depo):**
                      $$\\text{Kuota Donor} = \\max(0,\\; \\text{Stock} - (133\\% \\times \\text{Norm}))$$
                      *(Depo pengirim dijamin tetap menyisakan stok minimal **133% Norm / zona Blue** setelah mengirim).*
                    """
                )

    with tab_cases:
        with st.container(border=True):
            st.markdown("#### 📌 Case 1: Depo Status `Black` (Stockout) — Kapan Harus Interswitch vs Kapan Cukup Tunggu GIT?")
            st.markdown(
                """
                <div class="guide-case-box">
                <b>Situasi di Dashboard:</b><br>
                Anda memfilter <b>Wilayah: 33-JATIM SELATAN</b> dan melihat pada tabel <b>Top 10 Shortage Stock at Depo & Agen</b> terdapat dua item kritis:
                <ul>
                    <li><b>SKU A</b> di DP Malang: Norm = <code>1,000 KRT</code>, Stock = <code>0 KRT</code> (<b>Black</b>), GIT Transfer = <code>950 KRT</code>.</li>
                    <li><b>SKU B</b> di DP Malang: Norm = <code>800 KRT</code>, Stock = <code>20 KRT</code> (<b>Green</b>), GIT Transfer = <code>0 KRT</code>.</li>
                </ul>
                <b>Cara Membaca & Tindakan:</b><br>
                1. Untuk <b>SKU A</b>, meskipun stok fisik <code>0 KRT</code>, kolom <b>GIT Transfer</b> menunjukkan <code>950 KRT</code> sedang dalam perjalanan (Net Gap hanya <code>50 KRT</code>). Fokus tim cukup memantau estimasi tiba truk agar segera bongkar.<br>
                2. Untuk <b>SKU B</b>, <b>GIT Transfer = 0 KRT</b> (tidak ada suplai masuk). Klik tombol <b>⚡ Generate Interswitch</b> (atau unduh file <b>📥 Suggest Interswitch</b> di header <i>Executive Summary</i>). Sistem akan otomatis mencarikan Depo Umum lain yang memiliki stok <code>&gt; 133% Norm</code> dengan urutan: <b>Prioritas 1 (Wilayah yang Sama)</b> lalu <b>Prioritas 2 (Beda Wilayah dalam 1 Provinsi Jawa Timur)</b>.
                </div>
                """,
                unsafe_allow_html=True,
            )

        with st.container(border=True):
            st.markdown("#### 📌 Case 2: Membedakan Masalah Suplai Pabrik vs Bottleneck Distribusi LDC → Depo")
            st.markdown(
                """
                <div class="guide-case-box">
                <b>Situasi di Dashboard:</b><br>
                Pada 4 Kartu KPI di halaman <b>Executive Summary</b>, terlihat kartu <b>LDC (KRT)</b> memiliki Availability <b>118.5% (Biru)</b>, sedangkan kartu <b>DEPO Umum & SPM (KRT)</b> turun menjadi <b>54.2% (Kuning/Merah)</b> dan grafik <b>Trend BPR</b> menunjukkan proporsi warna <b>Black & Green</b> naik selama 4 hari berturut-turut.<br><br>
                <b>Cara Membaca & Tindakan:</b><br>
                1. Kondisi ini menandakan <b>stok barang sebenarnya tersedia di LDC</b>, namun terjadi hambatan pengiriman/alokasi dari LDC menuju Depo.<br>
                2. Buka menu <b>Shortage Stock</b>, filter <b>Lokasi: DEPO UMUM</b>, lalu export ke Excel sebagai daftar prioritas pembuatan DO/pengiriman segera dari LDC.<br>
                3. Sebaliknya, jika kartu <b>LDC (KRT)</b> juga rendah (misal <code>&lt; 65%</code>), maka masalah berada di hulu dan perlu segera dieskalasikan ke tim Supply Planning / PPIC.
                </div>
                """,
                unsafe_allow_html=True,
            )

        with st.container(border=True):
            st.markdown("#### 📌 Case 3: Mengendalikan Overstock (`Brown` / `Dark Grey`) & Mencegah Double Supply")
            st.markdown(
                """
                <div class="guide-case-box">
                <b>Situasi di Dashboard:</b><br>
                Anda membuka menu <b>Excess Stock</b> dan menemukan DP Bandung memiliki <b>SKU C</b> dengan Norm = <code>500 KRT</code>, Stock = <code>1,250 KRT</code> (<b>250% — Dark Grey</b>), namun di kolom <b>GIT Transfer</b> masih tercatat <code>300 KRT</code>.<br><br>
                <b>Cara Membaca & Tindakan:</b><br>
                1. Jika <code>300 KRT</code> GIT tersebut masuk, stok DP Bandung akan membengkak menjadi <code>1,550 KRT</code> (<code>310% Norm</code>).<br>
                2. Klik <b>⚡ Generate Interswitch</b> di halaman <i>Excess Stock</i> (atau cek sheet <b>Jabar</b> pada file Excel batch) untuk menyalurkan kelebihan stok DP Bandung ke Depo Umum lain di Provinsi Jawa Barat yang berstatus <i>Black/Green</i>.<br>
                3. Sistem menghitung maksimal stok yang boleh dikirim dari DP Bandung sebesar <code>1,250 - (133% × 500) = 585 KRT</code>, sehingga DP Bandung tetap aman di zona <b>Blue (133% Norm)</b> setelah transfer dilakukan.
                </div>
                """,
                unsafe_allow_html=True,
            )

        with st.container(border=True):
            st.markdown("#### 📌 Case 4: Menyikapi `Undefined Stock (Tosca)` vs `Discontinuing Stock (Hijau Lumut / [PO])`")
            st.markdown(
                """
                <div class="guide-case-box">
                <b>Situasi di Dashboard:</b><br>
                Pada grafik batang BPR Color muncul bar berwarna <b>Tosca</b> dan <b>Hijau Lumut</b>.<br><br>
                <b>Cara Membaca & Tindakan:</b><br>
                1. <b>Tosca (Undefined Stock):</b> Terjadi ketika gudang memiliki fisik stok (<code>Stock &gt; 0</code>), tetapi angka <code>Norm = 0</code>. Buka menu <b>Undefined Stock</b>, export datanya, lalu koordinasikan dengan tim Master Data / Demand Planning untuk mengecek apakah SKU tersebut produk baru yang belum didaftarkan Norm-nya atau stok retur/salah lokasi.<br>
                2. <b>Hijau Lumut (Discontinuing Stock):</b> Merupakan item yang mengandung tag <code>[PO]</code> (<i>Phase-Out</i>). Item ini tidak dihitung rasio Norm-nya karena targetnya adalah <b>menghabiskan sisa stok (clearance)</b> sebelum kedaluwarsa. Pantau menu <b>Discontinuing Stock</b> untuk mendorong program habiskan stok di titik-titik yang masih menyimpan qty besar.
                </div>
                """,
                unsafe_allow_html=True,
            )

        with st.container(border=True):
            st.markdown("#### 📌 Case 5: Audit Data di `Unknown Data` & Tarik Laporan Mingguan di `Download Excel Tren BPR`")
            st.markdown(
                """
                <div class="guide-case-box">
                <b>Situasi di Dashboard:</b><br>
                Anda ingin menyiapkan bahan evaluasi mingguan (Senin–Minggu) untuk rapat wilayah dan memastikan tidak ada data lokasi yang terlewat.<br><br>
                <b>Cara Membaca & Tindakan:</b><br>
                1. Cek menu <b>Unknown Data</b> terlebih dahulu untuk melihat apakah ada baris dengan <i>Wilayah kosong</i>, <i>Group Item kosong</i>, atau <i>Location Type tidak dikenal</i> (kolom <b>Reason</b> menjelaskan penyebab spesifik tiap baris).<br>
                2. Buka menu <b>Download Excel Tren BPR</b>, tentukan <b>Start Date</b> dan <b>End Date</b>, pilih <b>Wilayah / Depo</b> Anda, lalu klik tombol <b>🚀 Submit & Export</b>.<br>
                3. Setelah preview 10 baris muncul, klik <b>📥 Download File Excel</b> untuk mengunduh seluruh riwayat pergerakan stok harian lengkap dengan warna BPR-nya.
                </div>
                """,
                unsafe_allow_html=True,
            )

# ==============================================================================
# 11. HALAMAN ANALISIS UTAMA (GLOBAL CROSS-FILTER + VIEW CONTENT)
# ==============================================================================
else:
    if drive_error_msg is not None:
        raw_loaded_df = create_empty_bpr_df()
        active_meta = None
        sheet_name = "-"
    elif not drive_catalog or st.session_state.selected_bpr_date is None:
        raw_loaded_df = create_empty_bpr_df()
        active_meta = None
        sheet_name = "-"
    else:
        active_meta = active_meta_header or next(
            (x for x in drive_catalog if x["bpr_date"] == st.session_state.selected_bpr_date),
            drive_catalog[0],
        )
        try:
            raw_loaded_df, sheet_name, _ = load_bpr_file_by_id(
                active_meta["id"], active_meta["name"], active_meta["modifiedTime"], _schema_v=SCHEMA_VERSION
            )
            raw_loaded_df = ensure_bpr_schema(raw_loaded_df)
        except Exception as load_err:
            raw_loaded_df = create_empty_bpr_df()
            st.error(f"Gagal memuat file `{active_meta['name']}`: {load_err}")

    if not is_fullscreen_kiosk:
        with st.container(border=True):
            f_col1, f_col2, f_col3, f_col4 = st.columns([1.05, 1.35, 1.25, 1.35])

            with f_col1:
                if available_dates:
                    curr_date_idx = available_dates.index(st.session_state.selected_bpr_date)
                    chosen_date = st.selectbox(
                        "📅 Tanggal Analisis",
                        options=available_dates,
                        index=curr_date_idx,
                    )
                    if chosen_date != st.session_state.selected_bpr_date:
                        st.session_state.selected_bpr_date = chosen_date
                        st.session_state.inter_df = None
                        st.session_state.cat_show_inter = False
                        st.session_state.ai_exec_state = None
                        st.rerun()
                else:
                    st.selectbox(
                        "📅 Tanggal Analisis",
                        options=["Belum ada file"],
                        disabled=True,
                    )

            extra_locs = (
                sorted(set(raw_loaded_df["_loc_group"].unique()) - set(LOC_GROUP_OPTIONS))
                if (not raw_loaded_df.empty and "_loc_group" in raw_loaded_df.columns)
                else []
            )
            all_loc_opts = LOC_GROUP_OPTIONS + extra_locs
            st.session_state.ms_lokasi = [x for x in st.session_state.ms_lokasi if x in all_loc_opts]

            with f_col2:
                st.multiselect(
                    "📍 Lokasi (Multi-Select)",
                    options=all_loc_opts,
                    key="ms_lokasi",
                    placeholder="Semua Lokasi",
                )
                effective_lokasi = st.session_state.ms_lokasi

            df_step1 = (
                raw_loaded_df[raw_loaded_df["_loc_group"].isin(effective_lokasi)]
                if (not raw_loaded_df.empty and effective_lokasi)
                else raw_loaded_df
            )
            wilayah_opts = (
                sorted([w for w in df_step1["Wilayah"].unique() if str(w).strip() != ""])
                if not df_step1.empty
                else []
            )
            st.session_state.ms_wilayah = [w for w in st.session_state.ms_wilayah if w in wilayah_opts]

            with f_col3:
                st.multiselect(
                    "🗺️ Wilayah",
                    options=wilayah_opts,
                    key="ms_wilayah",
                    placeholder="Semua Wilayah",
                )

            df_step2 = (
                df_step1[df_step1["Wilayah"].isin(st.session_state.ms_wilayah)]
                if (not df_step1.empty and st.session_state.ms_wilayah)
                else df_step1
            )
            depo_opts = (
                sorted([d for d in df_step2["Destination"].unique() if str(d).strip() != ""])
                if not df_step2.empty
                else []
            )
            st.session_state.ms_depo = [d for d in st.session_state.ms_depo if d in depo_opts]

            with f_col4:
                st.multiselect(
                    "🏢 Depo / Destination",
                    options=depo_opts,
                    key="ms_depo",
                    placeholder="Semua Depo",
                )

            df_step3 = (
                df_step2[df_step2["Destination"].isin(st.session_state.ms_depo)]
                if (not df_step2.empty and st.session_state.ms_depo)
                else df_step2
            )
            df_for_kelompok = (
                df_step3[match_sku_search(df_step3["SKU_ID"], st.session_state.search_sku)]
                if (not df_step3.empty and str(st.session_state.search_sku).strip())
                else df_step3
            )
            kelompok_opts = (
                sorted([k for k in df_for_kelompok["Kelompok Item"].unique() if str(k).strip() != ""])
                if (not df_for_kelompok.empty and "Kelompok Item" in df_for_kelompok.columns)
                else []
            )
            st.session_state.ms_kelompok = [k for k in st.session_state.ms_kelompok if k in kelompok_opts]

            f2_col1, f2_col2 = st.columns([2.5, 2.5])
            with f2_col1:
                st.multiselect(
                    "📦 Kelompok Item (Multi-Select)",
                    options=kelompok_opts,
                    key="ms_kelompok",
                    placeholder="Semua Kelompok Item",
                )
            with f2_col2:
                st.text_input(
                    "🔍 Kode Item (SKU_ID)",
                    key="search_sku",
                    placeholder="Cari Kode Item / SKU_ID (pisahkan koma jika >1)...",
                )

            if drive_error_msg is not None:
                st.warning(
                    f"Koneksi Google Drive belum memuat file ({drive_error_msg}). Tampilan dalam mode kosong (*blank*)."
                )
            elif active_meta is None:
                st.info(
                    "Belum ada file Parquet BPR di Google Drive Source Folder. Silakan buka menu **Upload Data BPR** di sidebar untuk mengunggah file Excel."
                )
            else:
                loc_txt = ", ".join(effective_lokasi) if effective_lokasi else "Semua Lokasi"
                st.info(
                    f"Menampilkan Tanggal Analisis **`{active_meta['bpr_date']}`** • Sumber: **`{active_meta['name']}`** ({len(raw_loaded_df):,} baris, Sheet: `{sheet_name}`) • Filter Lokasi: **`{loc_txt}`**."
                )
    else:
        curr_slide_label = SLIDE_SEQUENCE[st.session_state.auto_slide_idx % len(SLIDE_SEQUENCE)]
        effective_lokasi = [] if curr_slide_label == "ALL" else [curr_slide_label]

    df = apply_all_cross_filters(
        raw_loaded_df,
        effective_lokasi,
        [] if is_fullscreen_kiosk else st.session_state.ms_wilayah,
        [] if is_fullscreen_kiosk else st.session_state.ms_depo,
        [] if is_fullscreen_kiosk else st.session_state.ms_kelompok,
        "" if is_fullscreen_kiosk else st.session_state.search_sku,
    )
    valid_df = df[~df["_excluded"]].copy() if not df.empty else create_empty_bpr_df()

    popup_is_showing = False
    if st.session_state.popup_trigger and st.session_state.popup_color and st.session_state.popup_scope_title:
        st.session_state.popup_trigger = False
        popup_is_showing = True
        open_bpr_drilldown_popup(
            df_scope=df,
            active_meta_info=active_meta,
            df_full_all=raw_loaded_df,
            active_color=st.session_state.popup_color,
            scope_title=st.session_state.popup_scope_title,
            loc_groups=st.session_state.popup_loc_groups,
            bpr_date=st.session_state.selected_bpr_date or "-",
        )

    # ==========================================================================
    # HELPER KOMPONEN EXECUTIVE SUMMARY
    # ==========================================================================
    def render_trend_section(
        trend_df: pd.DataFrame,
        key_suffix: str = "",
        chart_height: int | None = None,
        compact_header: bool = False,
    ):
        with st.container(border=True):
            if compact_header:
                th1, th2, th3 = st.columns([1.4, 1.0, 1.35])
            else:
                th1, th2, th3 = st.columns([2.9, 1.1, 1.5])
            with th1:
                st.markdown("**Trend BPR**")
                if not compact_header:
                    st.caption("Pergerakan historis hingga Tanggal Analisis sesuai filter aktif.")
            with th2:
                period_opts = ["7 Hari", "30 Hari (MTD)"]
                if st.session_state.trend_period not in period_opts:
                    st.session_state.trend_period = "7 Hari"
                selected_period = st.selectbox(
                    "Periode Tren",
                    options=period_opts,
                    index=period_opts.index(st.session_state.trend_period),
                    label_visibility="collapsed",
                    key=f"sel_trend_period{key_suffix}",
                )
                if selected_period != st.session_state.trend_period:
                    st.session_state.trend_period = selected_period
                    trigger_app_rerun()
            with th3:
                metric_opts = [
                    "Komposisi BPR Color (%)",
                    "Stock",
                    "Norm",
                    "Availability Stock (Stock / Norm)",
                ]
                if st.session_state.trend_metric not in metric_opts:
                    st.session_state.trend_metric = "Komposisi BPR Color (%)"
                selected_metric = st.selectbox(
                    "Pilih Metrik Tren",
                    options=metric_opts,
                    index=metric_opts.index(st.session_state.trend_metric),
                    label_visibility="collapsed",
                    key=f"sel_trend_metric{key_suffix}",
                )
                if selected_metric != st.session_state.trend_metric:
                    st.session_state.trend_metric = selected_metric
                    trigger_app_rerun()

            if trend_df.empty:
                st.info("Belum ada data historis untuk menampilkan grafik tren.")
                return

            if selected_metric == "Komposisi BPR Color (%)":
                fig_stack = go.Figure()
                for c in ORDER:
                    disp_c = LABEL.get(c, c)
                    pct_series = trend_df[f"pct_{c}"]
                    cnt_series = trend_df[f"cnt_{c}"]
                    text_labels = [f"{p:.1f}%" if p >= 5.0 else "" for p in pct_series]
                    custom_data = list(zip(cnt_series, trend_df["Total_Titik"]))

                    fig_stack.add_trace(
                        go.Bar(
                            x=trend_df["Tanggal"],
                            y=pct_series,
                            name=disp_c,
                            text=text_labels,
                            textposition="inside",
                            insidetextanchor="middle",
                            textfont=dict(color=FONTS[c], size=10 if compact_header else 11, family="sans-serif"),
                            marker=dict(
                                color=COLORS[c],
                                line=dict(color="rgba(255,255,255,0.35)", width=0.8),
                            ),
                            customdata=custom_data,
                            hovertemplate=(
                                f"<b>{disp_c}</b><br>"
                                "Tanggal: %{x}<br>"
                                "Proporsi: %{y:.1f}% (%{customdata[0]:,} dari %{customdata[1]:,} titik)"
                                "<extra></extra>"
                            ),
                        )
                    )

                fig_stack.update_layout(
                    barmode="stack",
                    showlegend=False,
                    height=chart_height if chart_height is not None else 305,
                    margin=dict(t=12, b=8, l=8, r=8),
                    paper_bgcolor="rgba(0,0,0,0)",
                    plot_bgcolor="rgba(0,0,0,0)",
                    xaxis=dict(type="category", showgrid=False, zeroline=False),
                    yaxis=dict(
                        range=[0, 100],
                        ticksuffix="%",
                        showgrid=False,
                        zeroline=False,
                    ),
                )
                st.plotly_chart(fig_stack, use_container_width=True, key=f"trend_chart_stacked{key_suffix}")
                return

            if selected_metric == "Stock":
                y_vals = trend_df["Stock"]
                text_vals = [f"{v:,.0f}" for v in y_vals]
                line_color = "#0284C7"
                hover_tpl = "Tanggal: %{x}<br>Total Stock: %{y:,.0f} KRT<extra></extra>"
                y_tick_suffix = ""
                y_sep = True
            elif selected_metric == "Norm":
                y_vals = trend_df["Norm"]
                text_vals = [f"{v:,.0f}" for v in y_vals]
                line_color = "#D97706"
                hover_tpl = "Tanggal: %{x}<br>Total Norm: %{y:,.0f} KRT<extra></extra>"
                y_tick_suffix = ""
                y_sep = True
            else:
                y_vals = trend_df["Availability"]
                text_vals = [f"{v:.1f}%" for v in y_vals]
                line_color = "#16A34A"
                hover_tpl = "Tanggal: %{x}<br>Availability Stock: %{y:.1f}%<extra></extra>"
                y_tick_suffix = "%"
                y_sep = False

            max_y = float(y_vals.max()) if len(y_vals) > 0 else 0.0
            fig = go.Figure()
            fig.add_trace(
                go.Scatter(
                    x=trend_df["Tanggal"],
                    y=y_vals,
                    mode="lines+markers+text",
                    name=selected_metric,
                    text=text_vals,
                    textposition="top center",
                    line=dict(color=line_color, width=3),
                    marker=dict(size=8 if compact_header else 9, color=line_color),
                    hovertemplate=hover_tpl,
                )
            )
            fig.update_layout(
                showlegend=False,
                height=chart_height if chart_height is not None else 270,
                margin=dict(t=24, b=8, l=8, r=16),
                paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="rgba(0,0,0,0)",
                xaxis=dict(type="category", showgrid=False, zeroline=False),
                yaxis=dict(
                    range=[0, max_y * 1.28 if max_y > 0 else 10],
                    showgrid=False,
                    zeroline=False,
                    ticksuffix=y_tick_suffix,
                    separatethousands=y_sep,
                ),
            )
            st.plotly_chart(fig, use_container_width=True, key=f"trend_chart_line{key_suffix}")


    def render_bpr_bar_section(
        sub_df: pd.DataFrame,
        scope_title: str,
        loc_groups: list,
        chart_key: str,
        chart_height: int = 340,
        right_margin: int = 85,
    ):
        active_sub = sub_df[~sub_df["_excluded"]] if not sub_df.empty else sub_df
        counts = [int((active_sub["_color"] == c).sum()) if not active_sub.empty else 0 for c in ORDER]
        total = sum(counts)
        labels_display = [LABEL.get(c, c) for c in ORDER]
        bar_text = [
            f"{(cnt / total * 100.0) if total > 0 else 0.0:.1f}% | {cnt:,}"
            for cnt in counts
        ]
        max_cnt = max(counts) if counts else 0

        fig = go.Figure(
            data=[
                go.Bar(
                    x=counts,
                    y=labels_display,
                    orientation="h",
                    text=bar_text,
                    textposition="outside",
                    cliponaxis=False,
                    marker=dict(
                        color=[COLORS[c] for c in ORDER],
                        line=dict(color="rgba(128,128,128,0.5)", width=1),
                    ),
                    hovertemplate="<b>%{y}</b><br>Distribusi: %{text}<extra></extra>",
                )
            ]
        )
        fig.update_layout(
            showlegend=False,
            margin=dict(t=8, b=8, l=8, r=right_margin),
            height=chart_height,
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            xaxis=dict(
                range=[0, max_cnt * 1.36 if max_cnt > 0 else 10],
                showgrid=False,
                zeroline=False,
            ),
            yaxis=dict(
                autorange="reversed",
                showgrid=False,
            ),
        )

        event = st.plotly_chart(
            fig,
            use_container_width=True,
            key=f"{chart_key}_{st.session_state.bar_chart_rev}",
            on_select="rerun",
            selection_mode="points",
        )
        if total > 0 and event and getattr(event, "selection", None) and event.selection.get("points"):
            pt = event.selection["points"][0]
            idx = pt.get("point_number")
            if idx is not None and 0 <= idx < len(ORDER):
                st.session_state.popup_trigger = True
                st.session_state.popup_color = ORDER[idx]
                st.session_state.popup_scope_title = scope_title
                st.session_state.popup_loc_groups = loc_groups
                st.session_state.popup_dest = None
                st.session_state.popup_show_inter = False
                st.session_state.bar_chart_rev += 1
                trigger_app_rerun()


    def render_top10_depo_avail_bar_section(
        sub_df: pd.DataFrame,
        mode: str,
        chart_key: str,
        chart_height: int = 320,
        right_margin: int = 72,
    ):
        """
        Grafik horizontal bar Top 10 Depo & Agen berdasarkan Availability Stock (Total Stock / Total Norm * 100%).
        - mode == 'under': Availability < 100% diurutkan dari terendah ke tertinggi
        - mode == 'over': Availability > 100% diurutkan dari tertinggi ke terendah
        """
        if not sub_df.empty:
            act_df = sub_df[~sub_df["_excluded"]].copy()
        else:
            act_df = pd.DataFrame()

        if act_df.empty:
            fig_empty = go.Figure(data=[go.Bar(x=[], y=[], orientation="h")])
            fig_empty.update_layout(
                showlegend=False,
                margin=dict(t=8, b=8, l=8, r=right_margin),
                height=chart_height,
                paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="rgba(0,0,0,0)",
                xaxis=dict(range=[0, 100], ticksuffix="%", showgrid=False, zeroline=False),
                yaxis=dict(showgrid=False),
            )
            st.plotly_chart(fig_empty, use_container_width=True, key=chart_key)
            return

        act_df["_dest_clean"] = act_df["Destination"].replace("", "(Blank)")
        agg = (
            act_df.groupby("_dest_clean", as_index=False)
            .agg(Norm=("Norm", "sum"), Stock=("Stock", "sum"))
            .rename(columns={"_dest_clean": "Destination"})
        )
        agg = agg[agg["Norm"] > 0].copy()

        if agg.empty:
            fig_empty = go.Figure(data=[go.Bar(x=[], y=[], orientation="h")])
            fig_empty.update_layout(
                showlegend=False,
                margin=dict(t=8, b=8, l=8, r=right_margin),
                height=chart_height,
                paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="rgba(0,0,0,0)",
                xaxis=dict(range=[0, 100], ticksuffix="%", showgrid=False, zeroline=False),
                yaxis=dict(showgrid=False),
            )
            st.plotly_chart(fig_empty, use_container_width=True, key=chart_key)
            return

        agg["Availability"] = (agg["Stock"] / agg["Norm"]) * 100.0
        agg["Diff"] = agg["Stock"] - agg["Norm"]

        if mode == "under":
            cand = (
                agg[agg["Availability"] < 100.0]
                .sort_values(["Availability", "Diff", "Destination"], ascending=[True, True, True])
                .head(10)
                .reset_index(drop=True)
            )
        else:
            cand = (
                agg[agg["Availability"] > 100.0]
                .sort_values(["Availability", "Diff", "Destination"], ascending=[False, False, True])
                .head(10)
                .reset_index(drop=True)
            )

        if cand.empty:
            fig_empty = go.Figure(data=[go.Bar(x=[], y=[], orientation="h")])
            fig_empty.update_layout(
                showlegend=False,
                margin=dict(t=8, b=8, l=8, r=right_margin),
                height=chart_height,
                paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="rgba(0,0,0,0)",
                xaxis=dict(range=[0, 100], ticksuffix="%", showgrid=False, zeroline=False),
                yaxis=dict(showgrid=False),
            )
            st.plotly_chart(fig_empty, use_container_width=True, key=chart_key)
            return

        bar_colors = [
            COLORS.get(bp_color_calc(float(r["Stock"]), float(r["Norm"])), "#0284C7")
            for _, r in cand.iterrows()
        ]
        bar_labels = [f"{v:.1f}%" for v in cand["Availability"]]
        custom_hover = list(zip(cand["Stock"], cand["Norm"], cand["Diff"]))
        max_x = float(cand["Availability"].max()) if not cand.empty else 0.0
        x_upper = max(105.0, max_x * 1.24) if mode == "under" else (max_x * 1.24 if max_x > 0 else 120.0)

        fig = go.Figure(
            data=[
                go.Bar(
                    x=cand["Availability"],
                    y=cand["Destination"],
                    orientation="h",
                    text=bar_labels,
                    textposition="outside",
                    cliponaxis=False,
                    customdata=custom_hover,
                    marker=dict(
                        color=bar_colors,
                        line=dict(color="rgba(128,128,128,0.5)", width=1),
                    ),
                    hovertemplate=(
                        "<b>%{y}</b><br>"
                        "Availability Stock: <b>%{x:.1f}%</b><br>"
                        "Total Stock: %{customdata[0]:,.0f} KRT<br>"
                        "Total Norm: %{customdata[1]:,.0f} KRT<br>"
                        "Selisih vs Norm: %{customdata[2]:+,.0f} KRT"
                        "<extra></extra>"
                    ),
                )
            ]
        )
        fig.update_layout(
            showlegend=False,
            margin=dict(t=8, b=8, l=8, r=right_margin),
            height=chart_height,
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            xaxis=dict(
                range=[0, x_upper],
                ticksuffix="%",
                showgrid=False,
                zeroline=False,
            ),
            yaxis=dict(
                autorange="reversed",
                showgrid=False,
            ),
        )
        st.plotly_chart(fig, use_container_width=True, key=chart_key)


    def render_top10_table(sub_df: pd.DataFrame, cats: list, mode: str, table_height: int | None = None):
        metric_col = "Qty Shortage (KRT)" if mode == "shortage" else "Qty Excess (KRT)"
        df_kwargs = {"hide_index": True, "use_container_width": True}
        if table_height is not None:
            df_kwargs["height"] = table_height

        if sub_df.empty:
            empty_disp = pd.DataFrame(columns=[
                "Kode Item", "SKU Name", "Location", "Norm", "Stock",
                "Physical BP", "GIT Transfer", metric_col
            ])
            st.dataframe(empty_disp, **df_kwargs)
            st.caption(f"Top 0 baris • Peringkat berdasarkan {metric_col}")
            return

        cand = sub_df[
            (sub_df["_color"].isin(cats))
            & (~sub_df["_excluded"])
            & (sub_df["Unit"].str.upper() == "KRT")
        ].copy()

        if mode == "shortage":
            cand["_topQty"] = np.maximum(0.0, cand["Norm"] - cand["Stock"] - cand["GIT Transfer"])
        else:
            cand["_topQty"] = np.maximum(0.0, cand["Stock"] - cand["Norm"])

        cand = cand[cand["_topQty"] > 0].sort_values("_topQty", ascending=False).head(10)

        disp = pd.DataFrame({
            "Kode Item": cand["SKU_ID"],
            "SKU Name": cand["SKU_Desc"],
            "Location": cand["Destination"],
            "Norm": cand["Norm"].map(lambda x: f"{x:,.0f}"),
            "Stock": cand["Stock"].map(lambda x: f"{x:,.0f}"),
            "Physical BP": cand["_bp_pct"],
            "GIT Transfer": cand["GIT Transfer"].map(lambda x: f"{x:,.0f}"),
            metric_col: cand["_topQty"].map(lambda x: f"{x:,.0f}"),
        })
        styled = style_bp_badge(disp, "Physical BP", cand["_color"])
        st.dataframe(styled, **df_kwargs)
        st.caption(f"Top {len(disp)} baris • Peringkat berdasarkan {metric_col}")


    def render_compact_kpi_card(title: str, norm_val: float, stock_val: float, git_val: float):
        avail_pct = (stock_val / norm_val * 100.0) if norm_val > 0 else 0.0
        avail_cls = get_avail_css_class(stock_val, norm_val)
        with st.container(border=True):
            st.markdown(f"<div class='kpi-card-title'>{title}</div>", unsafe_allow_html=True)
            c1, c2, c3, c4 = st.columns([1.08, 1.08, 0.9, 0.94])
            with c1:
                st.markdown(
                    f"<div class='kpi-sub-label'>Total Norm</div>"
                    f"<div class='kpi-num-val'>{norm_val:,.0f}</div>",
                    unsafe_allow_html=True,
                )
            with c2:
                st.markdown(
                    f"<div class='kpi-sub-label'>Total Stock</div>"
                    f"<div class='kpi-num-val'>{stock_val:,.0f}</div>",
                    unsafe_allow_html=True,
                )
            with c3:
                st.markdown(
                    f"<div class='kpi-sub-label'>GIT</div>"
                    f"<div class='kpi-num-val'>{git_val:,.0f}</div>",
                    unsafe_allow_html=True,
                )
            with c4:
                st.markdown(
                    f"<div class='kpi-sub-label'>Availability</div>"
                    f"<div class='kpi-avail-val {avail_cls}'>{avail_pct:.1f}%</div>",
                    unsafe_allow_html=True,
                )


    def render_exec_summary_dashboard(
        scope_df: pd.DataFrame,
        loc_list: list,
        wil_list: list,
        depo_list: list,
        kel_list: list,
        sku_q: str,
        key_suffix: str = "",
        slideshow_mode: bool = False,
    ):
        ldc_groups = ["LDC", "LDC PPI"]
        depo_kpi_groups = ["DEPO UMUM", "DEPO SPM"]
        depo_agen_groups = ["DEPO UMUM", "DEPO SPM", "AGEN UMUM"]
        lda_groups = ["LDC", "LDC PPI", "DEPO UMUM", "DEPO SPM", "AGEN UMUM"]

        lda_df = scope_df[scope_df["_loc_group"].isin(lda_groups)] if not scope_df.empty else create_empty_bpr_df()
        ldc_df = scope_df[scope_df["_loc_group"].isin(ldc_groups)] if not scope_df.empty else create_empty_bpr_df()
        depo_kpi_df = scope_df[scope_df["_loc_group"].isin(depo_kpi_groups)] if not scope_df.empty else create_empty_bpr_df()
        depo_agen_df = scope_df[scope_df["_loc_group"].isin(depo_agen_groups)] if not scope_df.empty else create_empty_bpr_df()

        uniq_sku = int(scope_df["SKU_ID"].nunique()) if not scope_df.empty else 0

        norm_lda = float(lda_df["Norm"].sum()) if not lda_df.empty else 0.0
        stock_lda = float(lda_df["Stock"].sum()) if not lda_df.empty else 0.0
        git_lda = float(lda_df["GIT Transfer"].sum()) if not lda_df.empty else 0.0

        norm_l = float(ldc_df["Norm"].sum()) if not ldc_df.empty else 0.0
        stock_l = float(ldc_df["Stock"].sum()) if not ldc_df.empty else 0.0
        git_l = float(ldc_df["GIT Transfer"].sum()) if not ldc_df.empty else 0.0

        norm_d = float(depo_kpi_df["Norm"].sum()) if not depo_kpi_df.empty else 0.0
        stock_d = float(depo_kpi_df["Stock"].sum()) if not depo_kpi_df.empty else 0.0
        git_d = float(depo_kpi_df["GIT Transfer"].sum()) if not depo_kpi_df.empty else 0.0

        # Baris 1: 4 Kartu KPI Ringkas
        k1, k2, k3, k4 = st.columns([0.55, 1.5, 1.47, 1.48])
        with k1:
            with st.container(border=True):
                st.markdown("<div class='kpi-card-title'>Unique SKU</div>", unsafe_allow_html=True)
                st.markdown(
                    f"<div class='kpi-sub-label'>Total SKU</div>"
                    f"<div class='kpi-num-val'>{uniq_sku:,}</div>",
                    unsafe_allow_html=True,
                )
        with k2:
            render_compact_kpi_card("Total LDC, DEPO & AGEN (KRT)", norm_lda, stock_lda, git_lda)
        with k3:
            render_compact_kpi_card("LDC (KRT)", norm_l, stock_l, git_l)
        with k4:
            render_compact_kpi_card("DEPO Umum & SPM (KRT)", norm_d, stock_d, git_d)

        trend_df = (
            build_trend_df(
                drive_catalog,
                st.session_state.selected_bpr_date,
                st.session_state.trend_period,
                loc_list,
                wil_list,
                depo_list,
                kel_list,
                sku_q,
                _schema_v=SCHEMA_VERSION,
            )
            if drive_catalog and st.session_state.selected_bpr_date
            else pd.DataFrame()
        )

        # ======================================================================
        # BARIS 1B: GEMINI AI EXECUTIVE SUMMARY (HANYA DI MODE NORMAL, DINAMIS)
        # ======================================================================
        if not slideshow_mode:
            filter_sig = (
                st.session_state.selected_bpr_date,
                tuple(sorted(loc_list)),
                tuple(sorted(wil_list)),
                tuple(sorted(depo_list)),
                tuple(sorted(kel_list)),
                str(sku_q or "").strip().upper(),
                st.session_state.trend_period,
            )
            if (
                st.session_state.ai_exec_state is not None
                and st.session_state.ai_exec_state.get("sig") != filter_sig
            ):
                st.session_state.ai_exec_state = None

            active_parts = []
            if loc_list:
                active_parts.append(f"Lokasi: {', '.join(loc_list)}")
            if wil_list:
                active_parts.append(f"Wilayah: {', '.join(wil_list)}")
            if depo_list:
                active_parts.append(f"Depo: {', '.join(depo_list)}")
            if kel_list:
                active_parts.append(f"Kelompok: {', '.join(kel_list)}")
            if str(sku_q or "").strip():
                active_parts.append(f"SKU: {str(sku_q).strip()}")
            filter_desc = " | ".join(active_parts) if active_parts else "Semua Lokasi, Wilayah & Produk"

            with st.container(border=True):
                has_ai_result = (
                    st.session_state.ai_exec_state is not None
                    and st.session_state.ai_exec_state.get("sig") == filter_sig
                )
                if has_ai_result:
                    ai_c1, ai_c2, ai_c3 = st.columns([3.7, 0.75, 0.65])
                else:
                    ai_c1, ai_c2 = st.columns([3.8, 1.3])
                    ai_c3 = None

                with ai_c1:
                    st.markdown("**✨ AI Executive Summary & Rekomendasi**")
                    st.caption(f"Scope analisis aktif: **{filter_desc}**")

                with ai_c2:
                    btn_ai_label = "🔄 Refresh" if has_ai_result else "✨ Generate AI Summary"
                    gen_ai_clicked = st.button(
                        btn_ai_label,
                        type="primary",
                        use_container_width=True,
                        disabled=scope_df.empty,
                        key="btn_gen_ai_exec",
                    )

                if ai_c3 is not None:
                    with ai_c3:
                        if st.button("✖️ Tutup", use_container_width=True, key="btn_close_ai_exec"):
                            st.session_state.ai_exec_state = None
                            st.rerun()

                if gen_ai_clicked:
                    with st.spinner("Gemini sedang menganalisis KPI, tren, dan rekomendasi replenishment..."):
                        try:
                            if active_meta is not None:
                                all_inter_cached = get_cached_interswitch(
                                    active_meta["id"],
                                    active_meta["name"],
                                    active_meta["modifiedTime"],
                                    _schema_v=SCHEMA_VERSION,
                                )
                            else:
                                all_inter_cached = run_interswitch_2tier(raw_loaded_df)

                            prompt_str = build_ai_executive_prompt(
                                bpr_date=st.session_state.selected_bpr_date or "-",
                                filter_summary=filter_desc,
                                trend_period=st.session_state.trend_period,
                                uniq_sku=uniq_sku,
                                norm_lda=norm_lda,
                                stock_lda=stock_lda,
                                git_lda=git_lda,
                                norm_l=norm_l,
                                stock_l=stock_l,
                                git_l=git_l,
                                norm_d=norm_d,
                                stock_d=stock_d,
                                git_d=git_d,
                                trend_df=trend_df,
                                ldc_df=ldc_df,
                                depo_agen_df=depo_agen_df,
                                all_inter_df=all_inter_cached,
                                raw_full_df=raw_loaded_df,
                                active_wilayah=wil_list,
                                active_depo=depo_list,
                                active_kelompok=kel_list,
                                active_sku_q=sku_q,
                            )
                            ai_text = generate_gemini_summary_cached(
                                prompt_str, _schema_v=SCHEMA_VERSION
                            )
                            st.session_state.ai_exec_state = {
                                "sig": filter_sig,
                                "text": ai_text,
                                "error": None,
                                "ts": datetime.now().strftime("%H:%M:%S"),
                            }
                        except Exception as ai_err:
                            st.session_state.ai_exec_state = {
                                "sig": filter_sig,
                                "text": None,
                                "error": str(ai_err),
                                "ts": datetime.now().strftime("%H:%M:%S"),
                            }

                curr_ai = st.session_state.ai_exec_state
                if curr_ai is not None and curr_ai.get("sig") == filter_sig:
                    if curr_ai.get("error"):
                        st.error(f"Gagal menghasilkan AI Summary: {curr_ai['error']}")
                    elif curr_ai.get("text"):
                        safe_ai_md = (
                            curr_ai["text"]
                            .replace("->", "→")
                            .replace("<-", "←")
                        )
                        st.markdown(
                            f"<div class='ai-insight-box'>\n\n{safe_ai_md}\n\n</div>",
                            unsafe_allow_html=True,
                        )
                        st.caption(f"Dihasilkan oleh Gemini pada pukul {curr_ai['ts']} • Otomatis reset jika filter diubah.")

        # Baris 2: Trend BPR & BPR Color
        if slideshow_mode:
            c_tr, c_ldc, c_depo = st.columns([1.55, 1.0, 1.0])
            with c_tr:
                render_trend_section(
                    trend_df,
                    key_suffix=key_suffix,
                    chart_height=250,
                    compact_header=True,
                )
            with c_ldc:
                with st.container(border=True):
                    st.markdown("**BPR Color at LDC**")
                    render_bpr_bar_section(
                        ldc_df,
                        "LDC",
                        ldc_groups,
                        f"bar_ldc{key_suffix}",
                        chart_height=250,
                        right_margin=72,
                    )
            with c_depo:
                with st.container(border=True):
                    st.markdown("**BPR Color at Depo & Agen**")
                    render_bpr_bar_section(
                        depo_agen_df,
                        "Depo & Agen",
                        depo_agen_groups,
                        f"bar_depo{key_suffix}",
                        chart_height=250,
                        right_margin=72,
                    )
        else:
            render_trend_section(trend_df, key_suffix=key_suffix)

            ch1, ch2 = st.columns(2)
            with ch1:
                with st.container(border=True):
                    st.markdown("**BPR Color at LDC**")
                    st.caption("Distribusi Physical BP Color (% | Jumlah Titik) untuk LDC & LDC PPI. Klik warna untuk Top 10 LDC.")
                    render_bpr_bar_section(ldc_df, "LDC", ldc_groups, f"bar_ldc{key_suffix}")
            with ch2:
                with st.container(border=True):
                    st.markdown("**BPR Color at Depo & Agen**")
                    st.caption("Distribusi Physical BP Color (% | Jumlah Titik) untuk DEPO Umum, DEPO SPM & AGEN Umum. Klik warna untuk Top 10 Depo & Agen.")
                    render_bpr_bar_section(depo_agen_df, "Depo & Agen", depo_agen_groups, f"bar_depo{key_suffix}")

        # Baris 3: Top 10 Depo & Agen Under & Over Availability Stock (Tampil di Mode Normal MAUPUN Slideshow)
        depo_bar_h = 250 if slideshow_mode else 320
        depo_bar_rm = 66 if slideshow_mode else 74
        db1, db2 = st.columns(2)
        with db1:
            with st.container(border=True):
                st.markdown("**Top 10 Depo & Agen Under Availability**")
                if not slideshow_mode:
                    st.caption("Availability < 100% • 10 Depo/Agen dengan rasio Total Stock / Total Norm terendah.")
                render_top10_depo_avail_bar_section(
                    depo_agen_df,
                    "under",
                    f"bar_top10_depo_under_avail{key_suffix}",
                    chart_height=depo_bar_h,
                    right_margin=depo_bar_rm,
                )
        with db2:
            with st.container(border=True):
                st.markdown("**Top 10 Depo & Agen Over Availability**")
                if not slideshow_mode:
                    st.caption("Availability > 100% • 10 Depo/Agen dengan rasio Total Stock / Total Norm tertinggi.")
                render_top10_depo_avail_bar_section(
                    depo_agen_df,
                    "over",
                    f"bar_top10_depo_over_avail{key_suffix}",
                    chart_height=depo_bar_h,
                    right_margin=depo_bar_rm,
                )

        # Baris 4: Tabel Top 10 Item Shortage & Excess (HANYA di Mode Normal, disembunyikan di Slideshow)
        if not slideshow_mode:
            t1, t2 = st.columns(2)
            with t1:
                with st.container(border=True):
                    st.markdown("**Top 10 Shortage Stock at LDC**")
                    st.caption("Black & Green • 10 SKU-Lokasi teratas berdasarkan gap terhadap Norm.")
                    render_top10_table(ldc_df, ["Black", "Green"], "shortage")
            with t2:
                with st.container(border=True):
                    st.markdown("**Top 10 Shortage Stock at Depo & Agen**")
                    st.caption("Black & Green • 10 SKU-Lokasi teratas berdasarkan gap terhadap Norm.")
                    render_top10_table(depo_agen_df, ["Black", "Green"], "shortage")

            t3, t4 = st.columns(2)
            with t3:
                with st.container(border=True):
                    st.markdown("**Top 10 Excess Stock at LDC**")
                    st.caption("Light Brown, Brown & Dark Grey • 10 SKU-Lokasi teratas berdasarkan excess.")
                    render_top10_table(ldc_df, ["LightBrown", "Brown", "DarkGrey"], "excess")
            with t4:
                with st.container(border=True):
                    st.markdown("**Top 10 Excess Stock at Depo & Agen**")
                    st.caption("Light Brown, Brown & Dark Grey • 10 SKU-Lokasi teratas berdasarkan excess.")
                    render_top10_table(depo_agen_df, ["LightBrown", "Brown", "DarkGrey"], "excess")

    # ==========================================================================
    # VIEW 1: EXECUTIVE SUMMARY (MODE NORMAL VS MODE AUTO-SLIDE LOOPING 20 DETIK)
    # ==========================================================================
    if st.session_state.active_view == "Executive Summary":
        if is_fullscreen_kiosk and not popup_is_showing and hasattr(st, "fragment"):
            @st.fragment(run_every=SLIDE_INTERVAL_SEC)
            def _exec_kiosk_slideshow_fragment():
                if st.session_state.get("auto_slide_just_started", False):
                    st.session_state.auto_slide_just_started = False
                else:
                    st.session_state.auto_slide_idx = (
                        st.session_state.get("auto_slide_idx", 0) + 1
                    ) % len(SLIDE_SEQUENCE)

                curr_idx = st.session_state.auto_slide_idx % len(SLIDE_SEQUENCE)
                curr_label = SLIDE_SEQUENCE[curr_idx]
                curr_loc_filter = [] if curr_label == "ALL" else [curr_label]

                st.markdown(
                    f"<div class='slide-banner'>🖥️ Full Screen Auto-Slide: Menampilkan <b>{curr_label}</b> ({curr_idx + 1} / {len(SLIDE_SEQUENCE)})</div>",
                    unsafe_allow_html=True,
                )

                slide_df = apply_all_cross_filters(
                    raw_loaded_df, curr_loc_filter, [], [], [], ""
                )
                render_exec_summary_dashboard(
                    scope_df=slide_df,
                    loc_list=curr_loc_filter,
                    wil_list=[],
                    depo_list=[],
                    kel_list=[],
                    sku_q="",
                    key_suffix="_kiosk",
                    slideshow_mode=True,
                )

            _exec_kiosk_slideshow_fragment()

        elif is_fullscreen_kiosk and not popup_is_showing:
            curr_idx = st.session_state.auto_slide_idx % len(SLIDE_SEQUENCE)
            curr_label = SLIDE_SEQUENCE[curr_idx]
            curr_loc_filter = [] if curr_label == "ALL" else [curr_label]
            st.markdown(
                f"<div class='slide-banner'>🖥️ Full Screen Auto-Slide: Menampilkan <b>{curr_label}</b> ({curr_idx + 1} / {len(SLIDE_SEQUENCE)})</div>",
                unsafe_allow_html=True,
            )
            render_exec_summary_dashboard(
                scope_df=df,
                loc_list=curr_loc_filter,
                wil_list=[],
                depo_list=[],
                kel_list=[],
                sku_q="",
                key_suffix="_kiosk_fb",
                slideshow_mode=True,
            )
            time.sleep(SLIDE_INTERVAL_SEC)
            st.session_state.auto_slide_idx = (st.session_state.auto_slide_idx + 1) % len(SLIDE_SEQUENCE)
            st.rerun()

        else:
            if is_fullscreen_kiosk:
                curr_idx = st.session_state.auto_slide_idx % len(SLIDE_SEQUENCE)
                curr_label = SLIDE_SEQUENCE[curr_idx]
                st.markdown(
                    f"<div class='slide-banner'>⏸️ Auto-Slide Dijeda Sementara (Pop-up Terbuka): <b>{curr_label}</b> ({curr_idx + 1} / {len(SLIDE_SEQUENCE)})</div>",
                    unsafe_allow_html=True,
                )
            render_exec_summary_dashboard(
                scope_df=df,
                loc_list=effective_lokasi,
                wil_list=[] if is_fullscreen_kiosk else st.session_state.ms_wilayah,
                depo_list=[] if is_fullscreen_kiosk else st.session_state.ms_depo,
                kel_list=[] if is_fullscreen_kiosk else st.session_state.ms_kelompok,
                sku_q="" if is_fullscreen_kiosk else st.session_state.search_sku,
                key_suffix="",
                slideshow_mode=is_fullscreen_kiosk,
            )

    # ==========================================================================
    # VIEW 2-6: CATEGORY VIEWS + GENERATE INTERSWITCH DI SHORTAGE & EXCESS
    # ==========================================================================
    elif st.session_state.active_view in [
        "Shortage Stock", "On Stock", "Excess Stock", "Undefined Stock", "Discontinuing Stock"
    ]:
        view_name = st.session_state.active_view
        conf_map = {
            "Shortage Stock": ["Black", "Green"],
            "On Stock": ["Yellow", "Red", "Blue"],
            "Excess Stock": ["LightBrown", "Brown", "DarkGrey"],
            "Undefined Stock": ["Tosca"],
            "Discontinuing Stock": ["Moss"],
        }
        target_colors = conf_map[view_name]
        supports_interswitch = view_name in ["Shortage Stock", "Excess Stock"]

        cat_df = valid_df.copy()
        if not cat_df.empty:
            cat_df = cat_df[cat_df["_color"].isin(target_colors)]
            cat_df["_group_clean"] = cat_df["Group Item"].replace("", "(Blank)")
            groups = sorted(cat_df["_group_clean"].unique().tolist(), key=lambda s: s.lower())
        else:
            groups = []

        with st.container(border=True):
            selected_group = st.selectbox(
                f"Cari / Pilih Group Item ({len(groups):,} Group Item tersedia)",
                options=["All Groups"] + groups,
                index=0,
            )

        if not cat_df.empty and selected_group != "All Groups":
            cat_df = cat_df[cat_df["_group_clean"] == selected_group]

        is_disc = view_name == "Discontinuing Stock"
        rule_txt = "identifikasi [PO], tanpa rasio Norm" if is_disc else ", ".join(target_colors)
        info_str = f"**{len(cat_df):,} baris** • **{len(groups)} Group Item** • {rule_txt}"
        if effective_lokasi:
            info_str += f" • Lokasi: **{', '.join(effective_lokasi)}**"
        if is_disc:
            uniq_pts = cat_df[cat_df["Destination"] != ""]["Destination"].nunique() if not cat_df.empty else 0
            tot_qty = float(cat_df["Stock"].sum()) if not cat_df.empty else 0.0
            info_str += f" • **{uniq_pts:,} titik unik** • Total Stock **{tot_qty:,.0f} KRT**"

        with st.container(border=True):
            if supports_interswitch:
                top_c1, top_c2, top_c3 = st.columns([3.2, 1.35, 1.15])
            else:
                top_c1, top_c3 = st.columns([4.5, 1.15])
                top_c2 = None

            with top_c1:
                st.markdown(info_str)

            if top_c2 is not None:
                with top_c2:
                    if st.button(
                        "⚡ Generate Interswitch",
                        type="primary",
                        use_container_width=True,
                        disabled=raw_loaded_df.empty,
                        key=f"btn_gen_inter_{view_name}",
                    ):
                        st.session_state.cat_show_inter = True

            with top_c3:
                slug = view_name.lower().split()[0]
                st.download_button(
                    "📥 Export to Excel",
                    data=build_category_excel(cat_df),
                    file_name=f"OT_{slug}_stock.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="secondary" if supports_interswitch else "primary",
                    use_container_width=True,
                    disabled=cat_df.empty,
                )

            if cat_df.empty:
                disp_cat = pd.DataFrame(columns=[
                    "SKU", "SKU Name", "Kelompok Item", "Group Item", "Norm (KRT)", "Stock (KRT)",
                    "Physical BP", "GIT Transfer (KRT)", "Location Type", "Destination"
                ])
                st.dataframe(disp_cat, hide_index=True, use_container_width=True, height=460)
            else:
                disp_cat = pd.DataFrame({
                    "SKU": cat_df["SKU_ID"],
                    "SKU Name": cat_df["SKU_Desc"],
                    "Kelompok Item": cat_df["Kelompok Item"] if "Kelompok Item" in cat_df.columns else "",
                    "Group Item": cat_df["Group Item"],
                    "Norm (KRT)": cat_df["Norm"].map(lambda x: f"{x:,.0f}"),
                    "Stock (KRT)": cat_df["Stock"].map(lambda x: f"{x:,.0f}"),
                    "Physical BP": "[PO]" if is_disc else cat_df["_bp_pct"],
                    "GIT Transfer (KRT)": cat_df["GIT Transfer"].map(lambda x: f"{x:,.0f}"),
                    "Location Type": cat_df["Location_Type"],
                    "Destination": cat_df["Destination"],
                })
                styled_cat = style_bp_badge(disp_cat, "Physical BP", cat_df["_color"])
                st.dataframe(styled_cat, hide_index=True, use_container_width=True, height=460)

        if supports_interswitch and st.session_state.cat_show_inter:
            with st.container(border=True):
                if active_meta is not None:
                    all_inter = get_cached_interswitch(
                        active_meta["id"],
                        active_meta["name"],
                        active_meta["modifiedTime"],
                        _schema_v=SCHEMA_VERSION,
                    )
                else:
                    all_inter = run_interswitch_2tier(raw_loaded_df)

                if st.session_state.ms_depo:
                    scope_label = ", ".join(st.session_state.ms_depo)
                elif st.session_state.ms_wilayah:
                    scope_label = ", ".join(st.session_state.ms_wilayah)
                elif effective_lokasi:
                    scope_label = ", ".join(effective_lokasi)
                else:
                    scope_label = view_name

                if all_inter.empty or cat_df.empty:
                    st.info(f"Tidak ditemukan rekomendasi transfer Depo-to-Depo untuk {scope_label}")
                else:
                    depo_cat = cat_df[cat_df["Location_Type"].str.upper() == "DEPO"]
                    target_dests = set(depo_cat["Destination"].unique())
                    target_skus = set(depo_cat["SKU_ID"].unique())

                    if view_name == "Shortage Stock":
                        inter_filtered = all_inter[
                            all_inter["Depo Tujuan"].isin(target_dests)
                            & all_inter["SKU"].isin(target_skus)
                        ].copy()
                    else:
                        inter_filtered = all_inter[
                            all_inter["Depo Pengirim"].isin(target_dests)
                            & all_inter["SKU"].isin(target_skus)
                        ].copy()

                    if inter_filtered.empty:
                        st.info(f"Tidak ditemukan rekomendasi transfer Depo-to-Depo untuk {scope_label}")
                    else:
                        cnt_same = int((inter_filtered["Tipe Wilayah"] == "Wilayah yang Sama").sum())
                        cnt_prov = int((inter_filtered["Tipe Wilayah"] == "Beda Wilayah (1 Provinsi)").sum())

                        ih1, ih2, ih3 = st.columns([2.6, 1.4, 1.15])
                        with ih1:
                            st.markdown("**Rekomendasi Interswitch**")
                            st.caption(
                                f"**{len(inter_filtered):,} rekomendasi** • **{cnt_same:,}** Wilayah yang Sama • **{cnt_prov:,}** Beda Wilayah (1 Provinsi)"
                            )
                        with ih2:
                            tipe_cat_filter = st.selectbox(
                                "Filter Tipe Wilayah",
                                options=["Semua Tipe Wilayah", "Wilayah yang Sama", "Beda Wilayah (1 Provinsi)"],
                                label_visibility="collapsed",
                                key=f"sel_tipe_inter_{view_name}",
                            )
                        with ih3:
                            slug_v = view_name.lower().split()[0]
                            st.download_button(
                                "📥 Export Interswitch",
                                data=build_interswitch_excel(inter_filtered),
                                file_name=f"OT_Interswitch_{slug_v}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                type="primary",
                                use_container_width=True,
                                key=f"dl_cat_inter_{view_name}",
                            )

                        if tipe_cat_filter != "Semua Tipe Wilayah":
                            inter_filtered = inter_filtered[
                                inter_filtered["Tipe Wilayah"] == tipe_cat_filter
                            ].copy()

                        st.dataframe(
                            format_interswitch_display_df(inter_filtered),
                            hide_index=True,
                            use_container_width=True,
                            height=420,
                        )

    # ==========================================================================
    # VIEW 7: INTERSWITCH RECOMMENDATION (TERSIMPAN - AKTIF JIKA SAKLAR = TRUE)
    # ==========================================================================
    elif st.session_state.active_view == "Interswitch Recommendation":
        with st.container(border=True):
            ic1, ic2, ic3 = st.columns([3.5, 1, 1.2])
            with ic1:
                st.markdown("**Rekomendasi Interswitch**")
                st.caption(
                    "Simulasi Depo ke Depo: **Prioritas 1** dari **Wilayah yang Sama**, **Prioritas 2** dari **Beda Wilayah (1 Provinsi)**. Receiver priority Black → Green; donor mempertahankan minimal 133% Norm."
                )
            with ic2:
                if st.button("⚡ Generate", type="primary", use_container_width=True, disabled=raw_loaded_df.empty):
                    if active_meta is not None:
                        full_inter = get_cached_interswitch(
                            active_meta["id"],
                            active_meta["name"],
                            active_meta["modifiedTime"],
                            _schema_v=SCHEMA_VERSION,
                        )
                    else:
                        full_inter = run_interswitch_2tier(raw_loaded_df)

                    if not full_inter.empty:
                        if st.session_state.ms_wilayah:
                            full_inter = full_inter[
                                full_inter["Wilayah Pengirim"].isin(st.session_state.ms_wilayah)
                                | full_inter["Wilayah Tujuan"].isin(st.session_state.ms_wilayah)
                            ].copy()
                        if st.session_state.ms_depo:
                            full_inter = full_inter[
                                full_inter["Depo Pengirim"].isin(st.session_state.ms_depo)
                                | full_inter["Depo Tujuan"].isin(st.session_state.ms_depo)
                            ].copy()
                    st.session_state.inter_df = full_inter
            with ic3:
                if st.session_state.inter_df is not None and not st.session_state.inter_df.empty:
                    st.download_button(
                        "📥 Export Excel",
                        data=build_interswitch_excel(st.session_state.inter_df),
                        file_name="OT_Interswitch_Recommendation_Styled.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )

            if st.session_state.inter_df is None or st.session_state.inter_df.empty:
                if raw_loaded_df.empty:
                    st.info("Belum ada data BPR. Silakan upload melalui menu **Upload Data BPR**.")
                elif st.session_state.inter_df is None:
                    st.info("Klik tombol **Generate** untuk menghitung simulasi Interswitch (1 Wilayah & 1 Provinsi).")
                else:
                    scope_txt = ", ".join(st.session_state.ms_depo or st.session_state.ms_wilayah) or "filter aktif"
                    st.info(f"Tidak ditemukan rekomendasi transfer Depo-to-Depo untuk {scope_txt}")

                empty_inter = pd.DataFrame(columns=[
                    "Tipe Wilayah", "SKU", "SKU Name", "Wilayah Pengirim", "Depo Pengirim",
                    "Norm Pengirim (KRT)", "Stock Pengirim (KRT)", "Status Pengirim",
                    "Wilayah Tujuan", "Depo Tujuan", "Status Tujuan",
                    "Suggest Interswitch (KRT)", "Norm Tujuan (KRT)", "Stock Tujuan (KRT)",
                    "GIT Transfer Tujuan (KRT)"
                ])
                st.dataframe(empty_inter, hide_index=True, use_container_width=True, height=520)
            else:
                idf_all = st.session_state.inter_df
                cnt_same = int((idf_all["Tipe Wilayah"] == "Wilayah yang Sama").sum())
                cnt_prov = int((idf_all["Tipe Wilayah"] == "Beda Wilayah (1 Provinsi)").sum())

                f_inter1, f_inter2 = st.columns([3.2, 1.8])
                with f_inter1:
                    st.success(
                        f"**{len(idf_all):,} rekomendasi simulasi** • **{cnt_same:,}** Wilayah yang Sama • **{cnt_prov:,}** Beda Wilayah (1 Provinsi)."
                    )
                with f_inter2:
                    tipe_filter = st.selectbox(
                        "Filter Tipe Wilayah",
                        options=["Semua Tipe Wilayah", "Wilayah yang Sama", "Beda Wilayah (1 Provinsi)"],
                        label_visibility="collapsed",
                    )

                idf = (
                    idf_all[idf_all["Tipe Wilayah"] == tipe_filter].copy()
                    if tipe_filter != "Semua Tipe Wilayah"
                    else idf_all
                )

                st.dataframe(
                    format_interswitch_display_df(idf),
                    hide_index=True,
                    use_container_width=True,
                    height=520,
                )

    # ==========================================================================
    # VIEW 8: UNKNOWN DATA
    # ==========================================================================
    elif st.session_state.active_view == "Unknown Data":
        known_loc = {"LDC", "Depo", "Agen", "LDC-PPI", "MT", "LDC-LP", "LDC-KP", "Plant"}
        known_colors = {
            "Black", "Green", "Yellow", "Red", "Blue",
            "LightBrown", "Brown", "DarkGrey", "Tosca", "Moss", "Hijau Lumut"
        }

        reasons_list = []
        for _, r in valid_df.iterrows():
            reasons = []
            if not r["SKU_ID"]:
                reasons.append("SKU Code kosong")
            if not r["SKU_Desc"]:
                reasons.append("SKU Name kosong")
            if not r["Group Item"]:
                reasons.append("Group Item kosong")
            if not r["Wilayah"]:
                reasons.append("Wilayah kosong")
            if not r["Location_Type"]:
                reasons.append("Location Type kosong")
            elif r["Location_Type"] not in known_loc:
                reasons.append(f"Location Type tidak dikenal: {r['Location_Type']}")

            clean_col = re.sub(r"\s+", "", str(r["Physical BP Color"] or ""))
            if clean_col not in known_colors:
                reasons.append(f"Physical BP Color tidak dikenal: {r['Physical BP Color']}")

            if pd.isna(r["Norm_raw"]) or pd.isna(r["Stock_raw"]):
                reasons.append("Norm/Stock bukan angka valid")

            reasons_list.append("; ".join(reasons))

        unk_df = valid_df.copy()
        if not unk_df.empty:
            unk_df["Reason"] = reasons_list
            unk_df = unk_df[unk_df["Reason"] != ""].copy()
        else:
            unk_df["Reason"] = pd.Series(dtype=str)

        with st.container(border=True):
            uc1, uc2 = st.columns([4, 1])
            with uc1:
                st.markdown("**Unknown Data**")
                st.caption(
                    f"**{len(unk_df):,} baris perlu pemeriksaan.** Baris Norm = 0 dan Stock = 0 dikecualikan. Unit KRT dan PCS sama-sama valid dan bukan alasan Unknown Data."
                )
            with uc2:
                st.download_button(
                    "📥 Export to Excel",
                    data=build_category_excel(unk_df),
                    file_name="OT_Unknown_Data.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True,
                    disabled=unk_df.empty,
                )

            if unk_df.empty:
                disp_unk = pd.DataFrame(columns=[
                    "SKU", "SKU Name", "Kelompok Item", "Group Item", "Norm (KRT)", "Stock (KRT)",
                    "Physical BP", "GIT Transfer (KRT)", "Location Type", "Destination", "Reason"
                ])
                st.dataframe(disp_unk, hide_index=True, use_container_width=True, height=520)
            else:
                disp_unk = pd.DataFrame({
                    "SKU": unk_df["SKU_ID"],
                    "SKU Name": unk_df["SKU_Desc"],
                    "Kelompok Item": unk_df["Kelompok Item"] if "Kelompok Item" in unk_df.columns else "",
                    "Group Item": unk_df["Group Item"],
                    "Norm (KRT)": unk_df["Norm"].map(lambda x: f"{x:,.0f}"),
                    "Stock (KRT)": unk_df["Stock"].map(lambda x: f"{x:,.0f}"),
                    "Physical BP": unk_df["_bp_pct"],
                    "GIT Transfer (KRT)": unk_df["GIT Transfer"].map(lambda x: f"{x:,.0f}"),
                    "Location Type": unk_df["Location_Type"],
                    "Destination": unk_df["Destination"],
                    "Reason": unk_df["Reason"],
                })
                styled_unk = style_bp_badge(disp_unk, "Physical BP", unk_df["_color"])
                st.dataframe(styled_unk, hide_index=True, use_container_width=True, height=520)
