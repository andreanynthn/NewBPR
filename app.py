import io
import re
from datetime import datetime
import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload

# ==============================================================================
# 1. KONFIGURASI GLOBAL & PALET WARNA (SESUAI APP_CONFIG & INDEX.HTML)
# ==============================================================================
st.set_page_config(
    page_title="OT Replenishment System - UPA",
    page_icon="📦",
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

MENU_ITEMS = [
    "Executive Summary",
    "Shortage Stock",
    "On Stock",
    "Excess Stock",
    "Undefined Stock",
    "Discontinuing Stock",
    "Interswitch Recommendation",
    "Unknown Data",
]

CANONICAL_PARQUET_COLS = [
    "SKU_ID", "SKU_Desc", "Group Item", "Norm", "Stock",
    "Physical BP", "Physical BP Color", "GIT Transfer",
    "Location_Type", "Destination", "Wilayah", "Unit", "Source", "BPRDate"
]

# ==============================================================================
# 2. KONEKSI GOOGLE DRIVE (READ & WRITE), ETL PARSER & KONVERSI PARQUET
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


def normalize_header(val) -> str:
    return re.sub(r"[^a-z0-9]", "", str(val or "").lower())


def resolve_bpr_headers(columns) -> dict:
    """Pemetaan header fleksibel sesuai resolveBprHeaders_ di Code2.txt + BPRDate."""
    normalized = [normalize_header(c) for c in columns]
    aliases = {
        "SKU_ID": ["SKU_ID", "SKU ID"],
        "SKU_Desc": ["SKU_Desc", "SKU Name", "SKU Desc"],
        "Group Item": ["Group Item", "Kelompok Item"],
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
        "Norm_raw", "Stock_raw", "Site", "_excluded", "_color", "_exec_loc", "_bp_pct"
    ]
    return pd.DataFrame(columns=cols)


def standardize_bpr_dataframe(raw_df: pd.DataFrame) -> pd.DataFrame:
    """Membersihkan raw dataframe menjadi struktur standar + aturan bisnis Index.html."""
    if len(raw_df) > 500000:
        raise ValueError("Jumlah baris melebihi batas aman 500.000 baris.")

    raw_df = raw_df.dropna(how="all").copy()
    if raw_df.empty:
        return create_empty_bpr_df()

    col_map = resolve_bpr_headers(list(raw_df.columns))

    df = pd.DataFrame()
    str_cols = [
        "SKU_ID", "SKU_Desc", "Group Item", "Physical BP Color",
        "Location_Type", "Destination", "Wilayah", "Unit", "Source"
    ]
    for col in str_cols:
        src = col_map[col]
        if src is not None:
            df[col] = raw_df[src].fillna("").astype(str).str.strip()
        else:
            df[col] = ""

    # Ekstrak & standarisasi kolom BPRDate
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

    # Simpan nilai asli (bisa NaN) untuk validasi Unknown Data & Excluded
    df["Norm_raw"] = to_number_or_nan(raw_df[col_map["Norm"]])
    df["Stock_raw"] = to_number_or_nan(raw_df[col_map["Stock"]])

    # Nilai numerik siap hitung (NaN -> 0 sesuai fungsi num() di Index.html)
    df["Norm"] = df["Norm_raw"].fillna(0.0)
    df["Stock"] = df["Stock_raw"].fillna(0.0)
    df["Physical BP"] = to_number_or_nan(raw_df[col_map["Physical BP"]]).fillna(0.0) if col_map["Physical BP"] else 0.0
    df["GIT Transfer"] = to_number_or_nan(raw_df[col_map["GIT Transfer"]]).fillna(0.0) if col_map["GIT Transfer"] else 0.0

    # Kolom sintetis Site untuk MT
    df["Site"] = np.where(
        df["Location_Type"].str.upper() == "MT",
        df["Destination"].str.upper(),
        "",
    )

    return apply_business_rules(df)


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


def extract_bpr_date_label(df: pd.DataFrame) -> str:
    """Mengambil tanggal dari kolom BPRDate untuk penamaan file BPR_ALL _(TANGGAL)."""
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
    return datetime.now().strftime("%Y-%m-%d")


def convert_df_to_parquet_bytes(df: pd.DataFrame) -> bytes:
    """Menyimpan kolom kanonik BPR ke format Parquet di memori."""
    export_df = df[CANONICAL_PARQUET_COLS].copy()
    buf = io.BytesIO()
    export_df.to_parquet(buf, engine="pyarrow", index=False)
    buf.seek(0)
    return buf.getvalue()


def upload_parquet_to_drive(folder_id: str, filename: str, parquet_bytes: bytes) -> str:
    """Langsung menyimpan (atau menimpa jika tanggal sama) file Parquet ke Google Drive Source Folder."""
    service = get_drive_service()
    safe_name = filename.replace("'", "\\'")
    query = f"'{folder_id}' in parents and name = '{safe_name}' and trashed = false"
    res = service.files().list(
        q=query,
        pageSize=1,
        fields="files(id, name)",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
    ).execute()

    existing = res.get("files", [])
    media = MediaIoBaseUpload(
        io.BytesIO(parquet_bytes),
        mimetype="application/octet-stream",
        resumable=True,
    )

    if existing:
        file_id = existing[0]["id"]
        service.files().update(
            fileId=file_id,
            media_body=media,
            supportsAllDrives=True,
        ).execute()
        return "diperbarui (overwrite) di Google Drive"
    else:
        meta = {"name": filename, "parents": [folder_id]}
        service.files().create(
            body=meta,
            media_body=media,
            fields="id",
            supportsAllDrives=True,
        ).execute()
        return "tersimpan otomatis ke Google Drive"


@st.cache_data(ttl=3600, show_spinner="Memeriksa file BPR di Google Drive...")
def load_latest_bpr_data(folder_id: str):
    service = get_drive_service()
    query = f"'{folder_id}' in parents and trashed = false"
    res = service.files().list(
        q=query,
        orderBy="modifiedTime desc",
        pageSize=100,
        fields="files(id, name, mimeType, modifiedTime)",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
    ).execute()

    files = res.get("files", [])
    candidate = next(
        (
            f for f in files
            if re.search(r"\.(parquet|xlsx|xls|csv)$", str(f.get("name", "")), re.I)
        ),
        None,
    )
    if not candidate:
        return create_empty_bpr_df(), None, None, None

    request = service.files().get_media(fileId=candidate["id"])
    buffer = io.BytesIO()
    downloader = MediaIoBaseDownload(buffer, request)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    buffer.seek(0)

    fname = candidate["name"]
    if fname.lower().endswith(".parquet"):
        raw_df = pd.read_parquet(buffer)
        sheet_used = "PARQUET"
    else:
        raw_df, sheet_used = parse_excel_or_csv_buffer(buffer, fname)

    df = standardize_bpr_dataframe(raw_df)

    mod_time = candidate.get("modifiedTime", "-")
    try:
        dt = datetime.fromisoformat(mod_time.replace("Z", "+00:00"))
        mod_time_str = dt.strftime("%d %b %Y %H:%M:%S")
    except Exception:
        mod_time_str = mod_time

    return df, fname, mod_time_str, sheet_used


# ==============================================================================
# 3. ATURAN BISNIS INTI (REPLIKA EXACT DARI INDEX.HTML)
# ==============================================================================
def apply_business_rules(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return create_empty_bpr_df()

    # excluded(r): Norm === 0 && Stock === 0
    df["_excluded"] = (df["Norm_raw"] == 0) & (df["Stock_raw"] == 0)

    # colorOf(r): [PO] -> Moss, sisanya normalisasi spasi Physical BP Color
    is_po = df["SKU_Desc"].str.contains(r"\[PO\]", case=False, regex=True, na=False)
    clean_color = df["Physical BP Color"].str.replace(r"\s+", "", regex=True)
    clean_color = clean_color.replace({"LightBrown": "LightBrown", "DarkGrey": "DarkGrey"})
    df["_color"] = np.where(is_po, "Moss", clean_color)

    # execLocation(r)
    lt_upper = df["Location_Type"].str.upper()
    site_upper = np.where(df["Site"] != "", df["Site"], df["Destination"].str.upper())
    site_series = pd.Series(site_upper, index=df.index)

    cond_ldc = lt_upper.isin(["LDC", "LDC-LP", "LDC-PPI"]) | (
        (lt_upper == "MT") & (site_series.str.contains("JAKARTA|SURABAYA", regex=True, na=False))
    )
    cond_depo = (lt_upper == "DEPO") | (
        (lt_upper == "MT") & (site_series.str.contains("JABAR|SEMARANG", regex=True, na=False))
    )
    df["_exec_loc"] = np.select([cond_ldc, cond_depo], ["LDC", "Depo"], default=None)

    # Rasio BP% display (aman dari pembagian 0 / float infinity)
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


# ==============================================================================
# 4. HELPER STYLING TABEL & EXPORT EXCEL (XLSX)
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
    """Replika exportXlsx() dari Index.html (11 kolom ber-styling)."""
    out = pd.DataFrame({
        "SKU": df_sub["SKU_ID"],
        "SKU Name": df_sub["SKU_Desc"],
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

        widths = [14, 42, 24, 14, 14, 14, 18, 16, 18, 38, 22]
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
            for c_idx in [4, 5, 8]:
                row[c_idx - 1].number_format = "#,##0"
            row[5].alignment = Alignment(horizontal="center", vertical="center")
            color_val = str(row[6].value or "")
            if color_val in excel_palette:
                bg, fg = excel_palette[color_val]
                row[6].fill = PatternFill("solid", fgColor=bg)
                row[6].font = Font(bold=True, color=fg)
                row[6].alignment = Alignment(horizontal="center", vertical="center")

    buf.seek(0)
    return buf.getvalue()


def build_interswitch_excel(inter_df: pd.DataFrame) -> bytes:
    """Replika exportInter() dari Index.html (15 kolom ber-styling)."""
    headers = [
        "SKU", "SKU Name", "Wilayah Pengirim", "Depo Pengirim",
        "Norm Pengirim (KRT)", "Stock Pengirim (KRT)", "GIT Transfer Pengirim (KRT)",
        "Status Pengirim", "Wilayah Tujuan", "Depo Tujuan", "Status Tujuan",
        "Suggest Interswitch (KRT)", "Norm Tujuan (KRT)", "Stock Tujuan (KRT)",
        "GIT Transfer Tujuan (KRT)",
    ]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Interswitch"

    ws.append(["OT REPLENISHMENT SYSTEM - UPA"])
    ws.append(["INTERSWITCH RECOMMENDATION | Simulasi transfer Depo ke Depo • Status menunjukkan warna Physical BP sebelum → sesudah transfer"])
    ws.append(headers)

    for _, r in inter_df.iterrows():
        ws.append([
            r["SKU"], r["SKU Name"], r["Wilayah Pengirim"], r["Depo Pengirim"],
            r["Norm Pengirim"], r["Stock Pengirim"], r["GIT Transfer Pengirim"],
            f"{r['senderBefore']} → {r['senderAfter']}",
            r["Wilayah Tujuan"], r["Depo Tujuan"],
            f"{r['receiverBefore']} → {r['receiverAfter']}",
            r["Suggest Interswitch"], r["Norm Tujuan"], r["Stock Tujuan"],
            r["GIT Transfer Tujuan"],
        ])

    last_col = len(headers)
    last_row = ws.max_row
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    ws.auto_filter.ref = f"A3:{openpyxl.utils.get_column_letter(last_col)}{last_row}"

    widths = [14, 38, 20, 34, 17, 17, 21, 24, 20, 34, 24, 23, 17, 17, 21]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    ws["A1"].fill = PatternFill("solid", fgColor="011834")
    ws["A1"].font = Font(bold=True, color="FFFFFF", sz=14)
    ws["A2"].fill = PatternFill("solid", fgColor="EAF0F6")
    ws["A2"].font = Font(italic=True, color="42536A", sz=10)

    for cell in ws[3]:
        cell.fill = PatternFill("solid", fgColor="011834")
        cell.font = Font(bold=True, color="FCCD64")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    bp_excel = {
        "Black": ("000000", "FFFFFF"), "Green": ("00FF00", "000000"),
        "Yellow": ("FFFF00", "000000"), "Red": ("FF0000", "FFFFFF"),
        "Blue": ("0000FF", "FFFFFF"), "LightBrown": ("BF9000", "000000"),
        "Brown": ("783F04", "FFFFFF"), "DarkGrey": ("666666", "FFFFFF"),
        "Tosca": ("6FDBE3", "000000"), "Moss": ("254B12", "FFFFFF"),
    }

    for idx_row in range(4, last_row + 1):
        rec = inter_df.iloc[idx_row - 4]
        for c_num in [5, 6, 7, 12, 13, 14, 15]:
            ws.cell(row=idx_row, column=c_num).number_format = "#,##0"

        for col_idx, status_key in [(8, rec["senderAfter"]), (11, rec["receiverAfter"])]:
            bg, fg = bp_excel.get(status_key, ("D9E1F2", "24364D"))
            cell = ws.cell(row=idx_row, column=col_idx)
            cell.fill = PatternFill("solid", fgColor=bg)
            cell.font = Font(bold=True, color=fg)
            cell.alignment = Alignment(horizontal="center", vertical="center")

        qty_cell = ws.cell(row=idx_row, column=12)
        qty_cell.fill = PatternFill("solid", fgColor="FFF5DF")
        qty_cell.font = Font(bold=True, color="011834")

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ==============================================================================
# 5. STATE MANAGEMENT & SIDEBAR NAVIGASI
# ==============================================================================
if "active_view" not in st.session_state:
    st.session_state.active_view = "Executive Summary"
if "chart_color" not in st.session_state:
    st.session_state.chart_color = None
if "chart_loc" not in st.session_state:
    st.session_state.chart_loc = None
if "inter_df" not in st.session_state:
    st.session_state.inter_df = None
if "uploaded_bpr_df" not in st.session_state:
    st.session_state.uploaded_bpr_df = None
if "uploaded_parquet_bytes" not in st.session_state:
    st.session_state.uploaded_parquet_bytes = None
if "uploaded_parquet_name" not in st.session_state:
    st.session_state.uploaded_parquet_name = None
if "uploaded_meta" not in st.session_state:
    st.session_state.uploaded_meta = None
if "drive_save_msg" not in st.session_state:
    st.session_state.drive_save_msg = None
if "last_uploaded_sig" not in st.session_state:
    st.session_state.last_uploaded_sig = None

with st.sidebar:
    st.markdown("### 📦 OT REPLENISHMENT - UPA")
    st.caption("BPR Inventory Intelligence")
    st.divider()

    selected_menu = st.radio(
        "Navigasi Menu",
        MENU_ITEMS,
        index=MENU_ITEMS.index(st.session_state.active_view),
        label_visibility="collapsed",
    )

    if selected_menu != st.session_state.active_view:
        st.session_state.active_view = selected_menu
        st.session_state.chart_color = None
        st.session_state.chart_loc = None
        st.rerun()

# ==============================================================================
# 6. HEADER, UPLOAD EXCEL -> AUTO PARQUET TO GDRIVE & SOURCE LOADER
# ==============================================================================
col_title, col_reset = st.columns([5, 1])
with col_title:
    st.title(st.session_state.active_view)
    st.caption("BPR Inventory Intelligence & Replenishment Simulation")
with col_reset:
    if st.button("Reset Filter", use_container_width=True):
        st.session_state.active_view = "Executive Summary"
        st.session_state.chart_color = None
        st.session_state.chart_loc = None
        st.rerun()

with st.container(border=True):
    src_col1, src_col2 = st.columns([1.6, 1])

    with src_col1:
        st.markdown("**Upload Excel BPR (Auto-Convert & Simpan ke Google Drive)**")
        uploaded_excel = st.file_uploader(
            "Upload file BPR (.xlsx / .xls) untuk konversi otomatis ke BPR_ALL _(TANGGAL).parquet langsung di Google Drive",
            type=["xlsx", "xls"],
            label_visibility="collapsed",
        )
        if uploaded_excel is not None:
            file_sig = f"{uploaded_excel.name}_{uploaded_excel.size}"
            if st.session_state.last_uploaded_sig != file_sig:
                with st.spinner("Membaca Excel & mengonversi ke Parquet..."):
                    try:
                        buf_xl = io.BytesIO(uploaded_excel.getvalue())
                        raw_xl_df, sheet_xl = parse_excel_or_csv_buffer(buf_xl, uploaded_excel.name)
                        clean_xl_df = standardize_bpr_dataframe(raw_xl_df)
                        bpr_date_str = extract_bpr_date_label(clean_xl_df)
                        pq_name = f"BPR_ALL _{bpr_date_str}.parquet"
                        pq_bytes = convert_df_to_parquet_bytes(clean_xl_df)

                        st.session_state.uploaded_bpr_df = clean_xl_df
                        st.session_state.uploaded_parquet_bytes = pq_bytes
                        st.session_state.uploaded_parquet_name = pq_name
                        st.session_state.uploaded_meta = (
                            uploaded_excel.name,
                            datetime.now().strftime("%d %b %Y %H:%M:%S"),
                            sheet_xl,
                        )
                        st.session_state.last_uploaded_sig = file_sig
                        st.session_state.inter_df = None

                        try:
                            folder_id = str(st.secrets["BPR_SOURCE_FOLDER_ID"]).strip()
                            save_status = upload_parquet_to_drive(folder_id, pq_name, pq_bytes)
                            load_latest_bpr_data.clear()
                            st.session_state.drive_save_msg = (
                                True,
                                f"File **`{pq_name}`** berhasil **{save_status}**.",
                            )
                        except Exception as drv_err:
                            st.session_state.drive_save_msg = (
                                False,
                                f"Data berhasil dimuat di dashboard, namun gagal simpan otomatis ke Drive: `{drv_err}`",
                            )
                    except Exception as up_err:
                        st.error(f"Gagal memproses file Excel: {up_err}")

    with src_col2:
        st.markdown("**Google Drive BPR Source**")
        st.caption("Muat ulang file Parquet terbaru dari Source Folder OT.")
        b1, b2 = st.columns(2)
        with b1:
            if st.button("🔄 Ambil BPR Terbaru", type="primary", use_container_width=True):
                load_latest_bpr_data.clear()
                st.session_state.uploaded_bpr_df = None
                st.session_state.uploaded_parquet_bytes = None
                st.session_state.uploaded_parquet_name = None
                st.session_state.drive_save_msg = None
                st.session_state.last_uploaded_sig = None
                st.session_state.inter_df = None
                st.rerun()
        with b2:
            if st.session_state.uploaded_parquet_bytes is not None:
                st.download_button(
                    f"⬇️ {st.session_state.uploaded_parquet_name}",
                    data=st.session_state.uploaded_parquet_bytes,
                    file_name=st.session_state.uploaded_parquet_name,
                    mime="application/octet-stream",
                    use_container_width=True,
                )

    # Tampilkan status sumber data aktif
    if st.session_state.uploaded_bpr_df is not None:
        df = st.session_state.uploaded_bpr_df
        orig_name, up_time, sheet_name = st.session_state.uploaded_meta
        ok_drive, msg_drive = st.session_state.drive_save_msg or (True, "")
        if ok_drive:
            st.success(
                f"Aktif dari **`{orig_name}`** ({len(df):,} baris, Sheet: `{sheet_name}`) • {msg_drive}"
            )
        else:
            st.warning(
                f"Aktif dari **`{orig_name}`** ({len(df):,} baris, Sheet: `{sheet_name}`) • {msg_drive}"
            )
    else:
        try:
            folder_id = str(st.secrets["BPR_SOURCE_FOLDER_ID"]).strip()
            df, filename, mod_time, sheet_name = load_latest_bpr_data(folder_id)
            if df.empty or filename is None:
                df = create_empty_bpr_df()
                st.info(
                    "Belum ada file Parquet BPR di Google Drive Source Folder. Tampilan saat ini dalam mode kosong (*blank*) — silakan upload file Excel BPR di atas."
                )
            else:
                st.info(
                    f"Berhasil memuat **{len(df):,} baris** dari **`{filename}`** (Sheet: `{sheet_name}`) • Last modified: `{mod_time}`."
                )
        except Exception as e:
            df = create_empty_bpr_df()
            st.warning(
                f"Koneksi Google Drive belum memuat file ({e}). Tampilan dalam mode kosong (*blank*) — silakan upload file Excel BPR di atas."
            )

valid_df = df[~df["_excluded"]].copy() if not df.empty else create_empty_bpr_df()

# ==============================================================================
# 7. VIEW 1: EXECUTIVE SUMMARY
# ==============================================================================
def render_pie_section(sub_df: pd.DataFrame, loc_name: str, chart_key: str):
    active_sub = sub_df[~sub_df["_excluded"]] if not sub_df.empty else sub_df
    counts = [int((active_sub["_color"] == c).sum()) if not active_sub.empty else 0 for c in ORDER]
    total = sum(counts)
    labels_display = [LABEL.get(c, c) for c in ORDER]

    fig = go.Figure(
        data=[
            go.Pie(
                labels=labels_display,
                values=counts,
                hole=0.52,
                marker=dict(
                    colors=[COLORS[c] for c in ORDER],
                    line=dict(color="#FFFFFF", width=2),
                ),
                textinfo="none",
                hovertemplate="%{label}: %{value:,} titik (%{percent})<extra></extra>",
            )
        ]
    )
    fig.update_layout(
        showlegend=False,
        margin=dict(t=10, b=10, l=10, r=10),
        height=270,
    )

    c_pie, c_leg = st.columns([1.15, 1])
    with c_pie:
        event = st.plotly_chart(
            fig,
            use_container_width=True,
            key=chart_key,
            on_select="rerun",
            selection_mode="points",
        )
        if total > 0 and event and getattr(event, "selection", None) and event.selection.get("points"):
            pt = event.selection["points"][0]
            idx = pt.get("point_number")
            if idx is not None and 0 <= idx < len(ORDER):
                clicked_color = ORDER[idx]
                if clicked_color == "Moss":
                    dest = "Discontinuing Stock"
                elif clicked_color == "Tosca":
                    dest = "Undefined Stock"
                elif clicked_color in ["Black", "Green"]:
                    dest = "Shortage Stock"
                elif clicked_color in ["Yellow", "Red", "Blue"]:
                    dest = "On Stock"
                else:
                    dest = "Excess Stock"

                st.session_state.active_view = dest
                st.session_state.chart_color = clicked_color
                st.session_state.chart_loc = loc_name
                st.rerun()

    with c_leg:
        leg_rows = []
        for c, cnt in zip(ORDER, counts):
            pct = (cnt / total * 100.0) if total > 0 else 0.0
            leg_rows.append({
                "Color": LABEL.get(c, c),
                "%": f"{pct:.1f}%",
                "Titik": f"{cnt:,}",
                "_raw_c": c,
            })
        leg_df = pd.DataFrame(leg_rows)
        styled_leg = leg_df[["Color", "%", "Titik"]].style.apply(
            lambda s: [
                f"background-color: {COLORS[leg_df.loc[i, '_raw_c']]}; color: {FONTS[leg_df.loc[i, '_raw_c']]}; font-weight: bold;"
                for i in s.index
            ],
            subset=["Color"],
        )
        st.dataframe(styled_leg, hide_index=True, use_container_width=True, height=270)


def render_top10_table(sub_df: pd.DataFrame, cats: list, mode: str):
    metric_col = "Qty Shortage (KRT)" if mode == "shortage" else "Qty Excess (KRT)"
    if sub_df.empty:
        empty_disp = pd.DataFrame(columns=[
            "Group Name", "SKU Name", "Location", "Norm", "Stock",
            "Physical BP", "GIT Transfer", metric_col
        ])
        st.dataframe(empty_disp, hide_index=True, use_container_width=True)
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
        "Group Name": cand["Group Item"],
        "SKU Name": cand["SKU_Desc"],
        "Location": cand["Destination"],
        "Norm": cand["Norm"].map(lambda x: f"{x:,.0f}"),
        "Stock": cand["Stock"].map(lambda x: f"{x:,.0f}"),
        "Physical BP": cand["_bp_pct"],
        "GIT Transfer": cand["GIT Transfer"].map(lambda x: f"{x:,.0f}"),
        metric_col: cand["_topQty"].map(lambda x: f"{x:,.0f}"),
    })
    styled = style_bp_badge(disp, "Physical BP", cand["_color"])
    st.dataframe(styled, hide_index=True, use_container_width=True)
    st.caption(f"Top {len(disp)} baris • Peringkat berdasarkan {metric_col}")


if st.session_state.active_view == "Executive Summary":
    ldc_df = df[df["_exec_loc"] == "LDC"] if not df.empty else create_empty_bpr_df()
    depo_df = df[df["_exec_loc"] == "Depo"] if not df.empty else create_empty_bpr_df()

    uniq_sku = int(df["SKU_ID"].nunique()) if not df.empty else 0
    norm_l = float(ldc_df["Norm"].sum()) if not ldc_df.empty else 0.0
    stock_l = float(ldc_df["Stock"].sum()) if not ldc_df.empty else 0.0
    norm_d = float(depo_df["Norm"].sum()) if not depo_df.empty else 0.0
    stock_d = float(depo_df["Stock"].sum()) if not depo_df.empty else 0.0

    # 4 Kartu KPI
    k1, k2, k3, k4 = st.columns(4)
    with k1:
        with st.container(border=True):
            st.caption("Jumlah Unique SKU")
            st.subheader(f"{uniq_sku:,}")
            st.caption("SKU berbeda pada seluruh data")
    with k2:
        with st.container(border=True):
            st.caption("LDC (Satuan KRT)")
            c_a, c_b = st.columns(2)
            c_a.metric("Total Norm", f"{norm_l:,.0f}")
            c_b.metric("Total Stock", f"{stock_l:,.0f}")
    with k3:
        with st.container(border=True):
            st.caption("Depo (Satuan KRT)")
            c_a, c_b = st.columns(2)
            c_a.metric("Total Norm", f"{norm_d:,.0f}")
            c_b.metric("Total Stock", f"{stock_d:,.0f}")
    with k4:
        with st.container(border=True):
            st.caption("LDC + Depo (Satuan KRT)")
            c_a, c_b = st.columns(2)
            c_a.metric("Total Norm", f"{(norm_l + norm_d):,.0f}")
            c_b.metric("Total Stock", f"{(stock_l + stock_d):,.0f}")

    # 2 Pie Charts (LDC & Depo)
    ch1, ch2 = st.columns(2)
    with ch1:
        with st.container(border=True):
            st.markdown("**BPR Color at LDC**")
            st.caption("Persentase distribusi Physical BP Color untuk LDC, LDC-LP, LDC-PPI, serta MT IA Jakarta & IA Surabaya. Klik segmen untuk membuka detail.")
            render_pie_section(ldc_df, "LDC", "pie_ldc")
    with ch2:
        with st.container(border=True):
            st.markdown("**BPR Color at Depo**")
            st.caption("Persentase distribusi Physical BP Color untuk Depo serta MT IA Jabar & IA Semarang. Klik segmen untuk membuka detail.")
            render_pie_section(depo_df, "Depo", "pie_depo")

    # 4 Tabel Top 10
    t1, t2 = st.columns(2)
    with t1:
        with st.container(border=True):
            st.markdown("**Top 10 Shortage Stock at LDC**")
            st.caption("Black & Green • 10 SKU-Lokasi teratas berdasarkan gap terhadap Norm.")
            render_top10_table(ldc_df, ["Black", "Green"], "shortage")
    with t2:
        with st.container(border=True):
            st.markdown("**Top 10 Shortage Stock at Depo**")
            st.caption("Black & Green • 10 SKU-Lokasi teratas berdasarkan gap terhadap Norm.")
            render_top10_table(depo_df, ["Black", "Green"], "shortage")

    t3, t4 = st.columns(2)
    with t3:
        with st.container(border=True):
            st.markdown("**Top 10 Excess Stock at LDC**")
            st.caption("Light Brown, Brown & Dark Grey • 10 SKU-Lokasi teratas berdasarkan excess.")
            render_top10_table(ldc_df, ["LightBrown", "Brown", "DarkGrey"], "excess")
    with t4:
        with st.container(border=True):
            st.markdown("**Top 10 Excess Stock at Depo**")
            st.caption("Light Brown, Brown & Dark Grey • 10 SKU-Lokasi teratas berdasarkan excess.")
            render_top10_table(depo_df, ["LightBrown", "Brown", "DarkGrey"], "excess")

# ==============================================================================
# 8. VIEW 2-6: CATEGORY VIEWS (SHORTAGE, ON STOCK, EXCESS, UNDEFINED, DISCONTINUING)
# ==============================================================================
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
    active_color = st.session_state.chart_color
    active_loc = st.session_state.chart_loc

    cat_df = valid_df.copy()
    if not cat_df.empty:
        if active_color:
            cat_df = cat_df[cat_df["_color"] == active_color]
        else:
            cat_df = cat_df[cat_df["_color"].isin(target_colors)]

        if active_loc:
            cat_df = cat_df[cat_df["_exec_loc"] == active_loc]

        cat_df["_group_clean"] = cat_df["Group Item"].replace("", "(Blank)")
        groups = sorted(cat_df["_group_clean"].unique().tolist(), key=lambda s: s.lower())
    else:
        groups = []

    with st.container(border=True):
        f_col1, f_col2 = st.columns([3, 1])
        with f_col1:
            selected_group = st.selectbox(
                f"Cari / Pilih Group Item ({len(groups):,} Group Item tersedia)",
                options=["All Groups"] + groups,
                index=0,
            )
        with f_col2:
            if active_color or active_loc:
                st.write("")
                if st.button("Hapus Filter Pie Chart", use_container_width=True):
                    st.session_state.chart_color = None
                    st.session_state.chart_loc = None
                    st.rerun()

    if not cat_df.empty and selected_group != "All Groups":
        cat_df = cat_df[cat_df["_group_clean"] == selected_group]

    is_disc = view_name == "Discontinuing Stock"
    rule_txt = "identifikasi [PO], tanpa rasio Norm" if is_disc else (
        f"Detail warna {LABEL.get(active_color, active_color)}" if active_color else ", ".join(target_colors)
    )
    info_str = f"**{len(cat_df):,} baris** • **{len(groups)} Group Item** • {rule_txt}"
    if active_loc:
        info_str += f" • **{active_loc}**"
    if is_disc:
        uniq_pts = cat_df[cat_df["Destination"] != ""]["Destination"].nunique() if not cat_df.empty else 0
        tot_qty = float(cat_df["Stock"].sum()) if not cat_df.empty else 0.0
        info_str += f" • **{uniq_pts:,} titik unik** • Total Stock **{tot_qty:,.0f} KRT**"

    with st.container(border=True):
        top_c1, top_c2 = st.columns([4, 1])
        with top_c1:
            st.markdown(info_str)
        with top_c2:
            slug = view_name.lower().split()[0]
            st.download_button(
                "📥 Export to Excel",
                data=build_category_excel(cat_df),
                file_name=f"OT_{slug}_stock.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
                disabled=cat_df.empty,
            )

        if cat_df.empty:
            disp_cat = pd.DataFrame(columns=[
                "SKU", "SKU Name", "Group Item", "Norm (KRT)", "Stock (KRT)",
                "Physical BP", "GIT Transfer (KRT)", "Location Type", "Destination"
            ])
            st.dataframe(disp_cat, hide_index=True, use_container_width=True, height=520)
        else:
            disp_cat = pd.DataFrame({
                "SKU": cat_df["SKU_ID"],
                "SKU Name": cat_df["SKU_Desc"],
                "Group Item": cat_df["Group Item"],
                "Norm (KRT)": cat_df["Norm"].map(lambda x: f"{x:,.0f}"),
                "Stock (KRT)": cat_df["Stock"].map(lambda x: f"{x:,.0f}"),
                "Physical BP": "[PO]" if is_disc else cat_df["_bp_pct"],
                "GIT Transfer (KRT)": cat_df["GIT Transfer"].map(lambda x: f"{x:,.0f}"),
                "Location Type": cat_df["Location_Type"],
                "Destination": cat_df["Destination"],
            })
            styled_cat = style_bp_badge(disp_cat, "Physical BP", cat_df["_color"])
            st.dataframe(styled_cat, hide_index=True, use_container_width=True, height=520)

# ==============================================================================
# 9. VIEW 7: INTERSWITCH RECOMMENDATION (REPLIKA EXACT RUNINTER DI INDEX.HTML)
# ==============================================================================
elif st.session_state.active_view == "Interswitch Recommendation":
    def run_interswitch_exact(df_all: pd.DataFrame) -> pd.DataFrame:
        if df_all.empty:
            return pd.DataFrame()

        depo = df_all[
            (df_all["Location_Type"] == "Depo")
            & (~df_all["_excluded"])
            & (~df_all["SKU_Desc"].str.contains(r"\[PO\]", case=False, regex=True, na=False))
            & (df_all["Unit"].str.upper() == "KRT")
        ].copy()

        priority = {"Black": 0, "Green": 1}
        recs = []

        for (sku_id, wilayah), grp in depo.groupby(["SKU_ID", "Wilayah"], sort=False):
            records = grp.to_dict("records")
            donors = sorted(
                [r for r in records if r["Norm"] > 0 and r["Stock"] > r["Norm"] * 1.33],
                key=lambda x: x["Stock"],
                reverse=True,
            )
            receivers = sorted(
                [r for r in records if r["Norm"] > 0 and r["_color"] in priority],
                key=lambda x: priority[x["_color"]],
            )

            for d in donors:
                available = d["Stock"] - d["Norm"] * 1.33
                for t in receivers:
                    if d["Destination"] == t["Destination"] or available <= 0:
                        continue
                    need = max(0.0, t["Norm"] - t["Stock"] - t["GIT Transfer"])
                    qty = min(available, need)
                    if qty <= 0:
                        continue

                    sender_before = d["Stock"]
                    sender_after = sender_before - qty
                    receiver_before = t["Stock"]
                    receiver_after = receiver_before + qty

                    recs.append({
                        "SKU": d["SKU_ID"],
                        "SKU Name": d["SKU_Desc"],
                        "Wilayah Pengirim": d["Wilayah"],
                        "Depo Pengirim": d["Destination"],
                        "Norm Pengirim": d["Norm"],
                        "Stock Pengirim": d["Stock"],
                        "GIT Transfer Pengirim": d["GIT Transfer"],
                        "senderBefore": bp_color_calc(sender_before, d["Norm"]),
                        "senderAfter": bp_color_calc(sender_after, d["Norm"]),
                        "Wilayah Tujuan": t["Wilayah"],
                        "Depo Tujuan": t["Destination"],
                        "receiverBefore": bp_color_calc(receiver_before, t["Norm"]),
                        "receiverAfter": bp_color_calc(receiver_after, t["Norm"]),
                        "Suggest Interswitch": qty,
                        "Norm Tujuan": t["Norm"],
                        "Stock Tujuan": t["Stock"],
                        "GIT Transfer Tujuan": t["GIT Transfer"],
                    })
                    available -= qty

        return pd.DataFrame(recs)

    with st.container(border=True):
        ic1, ic2, ic3 = st.columns([3.5, 1, 1.2])
        with ic1:
            st.markdown("**Interswitch Recommendation**")
            st.caption("Simulasi Depo ke Depo dalam SKU dan Wilayah yang sama. Receiver priority Black → Green only; donor mempertahankan minimal 133% Norm; receiver maksimal 100% Norm.")
        with ic2:
            if st.button("⚡ Generate", type="primary", use_container_width=True, disabled=df.empty):
                st.session_state.inter_df = run_interswitch_exact(df)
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
            if df.empty:
                st.info("Belum ada data BPR. Upload file Excel BPR di atas terlebih dahulu.")
            elif st.session_state.inter_df is None:
                st.info("Klik tombol **Generate** untuk menghitung simulasi.")
            else:
                st.warning("Tidak ditemukan pasangan donor & receiver yang memenuhi kriteria.")

            empty_inter = pd.DataFrame(columns=[
                "SKU", "SKU Name", "Wilayah Pengirim", "Depo Pengirim",
                "Norm Pengirim", "Stock Pengirim", "GIT Transfer Pengirim",
                "Status Pengirim", "Wilayah Tujuan", "Depo Tujuan", "Status Tujuan",
                "Suggest Interswitch", "Norm Tujuan", "Stock Tujuan", "GIT Transfer Tujuan"
            ])
            st.dataframe(empty_inter, hide_index=True, use_container_width=True, height=520)
        else:
            idf = st.session_state.inter_df
            st.success(f"**{len(idf):,} rekomendasi simulasi.** Dampak status dihitung dari Stock sebelum dan sesudah transfer; tidak ada transfer yang dieksekusi.")

            disp_inter = pd.DataFrame({
                "SKU": idf["SKU"],
                "SKU Name": idf["SKU Name"],
                "Wilayah Pengirim": idf["Wilayah Pengirim"],
                "Depo Pengirim": idf["Depo Pengirim"],
                "Norm Pengirim": idf["Norm Pengirim"].map(lambda x: f"{x:,.0f}"),
                "Stock Pengirim": idf["Stock Pengirim"].map(lambda x: f"{x:,.0f}"),
                "GIT Transfer Pengirim": idf["GIT Transfer Pengirim"].map(lambda x: f"{x:,.0f}"),
                "Status Pengirim": idf["senderBefore"] + " → " + idf["senderAfter"],
                "Wilayah Tujuan": idf["Wilayah Tujuan"],
                "Depo Tujuan": idf["Depo Tujuan"],
                "Status Tujuan": idf["receiverBefore"] + " → " + idf["receiverAfter"],
                "Suggest Interswitch": idf["Suggest Interswitch"].map(lambda x: f"{x:,.0f}"),
                "Norm Tujuan": idf["Norm Tujuan"].map(lambda x: f"{x:,.0f}"),
                "Stock Tujuan": idf["Stock Tujuan"].map(lambda x: f"{x:,.0f}"),
                "GIT Transfer Tujuan": idf["GIT Transfer Tujuan"].map(lambda x: f"{x:,.0f}"),
            })
            st.dataframe(disp_inter, hide_index=True, use_container_width=True, height=520)

# ==============================================================================
# 10. VIEW 8: UNKNOWN DATA (REPLIKA EXACT RENDERUNKNOWN DI INDEX.HTML)
# ==============================================================================
elif st.session_state.active_view == "Unknown Data":
    known_loc = {"LDC", "Depo", "Agen", "LDC-PPI", "MT", "LDC-LP", "Plant"}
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
                "SKU", "SKU Name", "Group Item", "Norm (KRT)", "Stock (KRT)",
                "Physical BP", "GIT Transfer (KRT)", "Location Type", "Destination", "Reason"
            ])
            st.dataframe(disp_unk, hide_index=True, use_container_width=True, height=520)
        else:
            disp_unk = pd.DataFrame({
                "SKU": unk_df["SKU_ID"],
                "SKU Name": unk_df["SKU_Desc"],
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
