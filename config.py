"""Konfigurasi global, palet warna BPR, daftar menu, CSS, dan pembaca secret."""

OT_LOGO_URL = "https://www.ot.id/_next/image?url=%2Fot-logo.png&w=256&q=75"
MODULE_VERSION = "v24_sync_all_modules"
SCHEMA_VERSION = "v24_sync_all_modules"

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
    "LightBrown", "Brown", "DarkGrey", "Tosca", "Moss",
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

LDC_GROUPS = ["LDC", "LDC PPI"]
DEPO_KPI_GROUPS = ["DEPO UMUM", "DEPO SPM"]
DEPO_AGEN_GROUPS = ["DEPO UMUM", "DEPO SPM", "AGEN UMUM"]
LDA_GROUPS = ["LDC", "LDC PPI", "DEPO UMUM", "DEPO SPM", "AGEN UMUM"]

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
    "Location_Type", "Destination", "Wilayah", "Unit", "Source", "BPRDate",
]

GLOBAL_CSS = """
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
        font-size: 1.15rem;
        font-weight: 800;
        white-space: nowrap;
        padding: 2px 10px;
        border-radius: 6px;
        display: inline-block;
        text-align: center;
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
    .cf-banner {
        padding: 6px 12px;
        border-radius: 7px;
        background: rgba(245, 158, 11, 0.14);
        border: 1px solid rgba(245, 158, 11, 0.45);
        font-size: 0.85rem;
        font-weight: 600;
        margin-top: 6px;
        margin-bottom: 2px;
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

    /* Warna Dinamis Availability Stok PERSIS sesuai Rules & Kode Warna BPR (Light & Dark Mode) */
    .avail-black  { color: #FFFFFF !important; background-color: #000000 !important; border: 1px solid #4B5563; }
    .avail-green  { color: #000000 !important; background-color: #00FF00 !important; }
    .avail-yellow { color: #000000 !important; background-color: #FFFF00 !important; }
    .avail-red    { color: #FFFFFF !important; background-color: #FF0000 !important; }
    .avail-blue   { color: #FFFFFF !important; background-color: #0000FF !important; }
    .avail-lbrown { color: #000000 !important; background-color: #BF9000 !important; }
    .avail-brown  { color: #FFFFFF !important; background-color: #783F04 !important; }
    .avail-dgrey  { color: #FFFFFF !important; background-color: #666666 !important; }
    .avail-tosca  { color: #000000 !important; background-color: #6FDBE3 !important; }
    .avail-moss   { color: #FFFFFF !important; background-color: #254B12 !important; }

    @media (prefers-color-scheme: dark) {
        .avail-black  { color: #FFFFFF !important; background-color: #000000 !important; border: 1px solid #6B7280; }
        .avail-green  { color: #000000 !important; background-color: #00FF00 !important; }
        .avail-yellow { color: #000000 !important; background-color: #FFFF00 !important; }
        .avail-red    { color: #FFFFFF !important; background-color: #FF0000 !important; }
        .avail-blue   { color: #FFFFFF !important; background-color: #0000FF !important; }
        .avail-lbrown { color: #000000 !important; background-color: #BF9000 !important; }
        .avail-brown  { color: #FFFFFF !important; background-color: #783F04 !important; }
        .avail-dgrey  { color: #FFFFFF !important; background-color: #666666 !important; }
        .avail-tosca  { color: #000000 !important; background-color: #6FDBE3 !important; }
        .avail-moss   { color: #FFFFFF !important; background-color: #254B12 !important; }
    }
    [data-theme="dark"] .avail-black  { color: #FFFFFF !important; background-color: #000000 !important; border: 1px solid #6B7280; }
    [data-theme="dark"] .avail-green  { color: #000000 !important; background-color: #00FF00 !important; }
    [data-theme="dark"] .avail-yellow { color: #000000 !important; background-color: #FFFF00 !important; }
    [data-theme="dark"] .avail-red    { color: #FFFFFF !important; background-color: #FF0000 !important; }
    [data-theme="dark"] .avail-blue   { color: #FFFFFF !important; background-color: #0000FF !important; }
    [data-theme="dark"] .avail-lbrown { color: #000000 !important; background-color: #BF9000 !important; }
    [data-theme="dark"] .avail-brown  { color: #FFFFFF !important; background-color: #783F04 !important; }
    [data-theme="dark"] .avail-dgrey  { color: #FFFFFF !important; background-color: #666666 !important; }
    [data-theme="dark"] .avail-tosca  { color: #000000 !important; background-color: #6FDBE3 !important; }
    [data-theme="dark"] .avail-moss   { color: #FFFFFF !important; background-color: #254B12 !important; }
    </style>
"""

KIOSK_CSS = """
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
"""


def _read_secret_flexible(key_candidates: tuple) -> str | None:
    """Membaca kunci dari top-level st.secrets maupun di dalam section (misal [gcp_oauth])."""
    import streamlit as st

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
