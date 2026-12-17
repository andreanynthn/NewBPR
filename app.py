"""Entry point utama Streamlit — OT Replenishment System (Modular Version)."""

import importlib
import re
import time

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

MODULE_VERSION = "v24_sync_all_modules"
EXPECTED_MODULE_VERSION = "v24_sync_all_modules"


def _verify_module_sync():
    """Memastikan seluruh 7 file modul di repository berada pada versi yang sama sebelum import simbol."""
    required_modules = [
        ("config", "config.py"),
        ("data_service", "data_service.py"),
        ("interswitch", "interswitch.py"),
        ("excel_export", "excel_export.py"),
        ("ai_summary", "ai_summary.py"),
        ("ui_views", "ui_views.py"),
    ]
    outdated = []
    failed = []
    for mod_name, file_name in required_modules:
        try:
            mod = importlib.import_module(mod_name)
        except Exception as err:
            failed.append((file_name, str(err)))
            continue
        mod_ver = getattr(mod, "MODULE_VERSION", "lama (tanpa tag versi)")
        if mod_ver != EXPECTED_MODULE_VERSION:
            outdated.append((file_name, mod_ver))

    if outdated or failed:
        st.set_page_config(
            page_title="OT Replenishment System - Update Modul Diperlukan",
            layout="wide",
        )
        st.error(
            f"⚠️ **Versi modul belum sinkron (`app.py`: `{EXPECTED_MODULE_VERSION}`).** "
            "Upload & timpa **semua 7 file `.py`** sekaligus dari paket ZIP terbaru ke root repository GitHub, "
            "lalu lakukan **Reboot app** di Streamlit Cloud."
        )
        if outdated:
            st.markdown("**File yang masih versi lama:**")
            for fn, mv in outdated:
                st.markdown(f"- `{fn}` → terdeteksi versi `{mv}` (harus `{EXPECTED_MODULE_VERSION}`)")
        if failed:
            st.markdown("**File yang gagal dimuat:**")
            for fn, msg in failed:
                st.markdown(f"- `{fn}` → `{msg}`")
        st.info(
            "Tips: Ekstrak seluruh isi ZIP terbaru, pastikan tidak ada file duplikat berakhiran angka "
            "(seperti `interswitch_3.py` / `ui_views_5.py`), drag & drop ke-7 file ke root repo, "
            "**Commit changes**, lalu **Manage app → ⋮ → Reboot app**."
        )
        st.stop()


_verify_module_sync()

from config import (
    GLOBAL_CSS,
    KIOSK_CSS,
    LOC_GROUP_OPTIONS,
    MENU_ITEMS,
    OT_LOGO_URL,
    SCHEMA_VERSION,
    SLIDE_INTERVAL_SEC,
    SLIDE_SEQUENCE,
)
from data_service import (
    apply_all_cross_filters,
    create_empty_bpr_df,
    ensure_bpr_schema,
    extract_folder_id,
    list_bpr_parquet_catalog,
    load_bpr_file_by_id,
    match_sku_search,
)
from excel_export import (
    build_batch_interswitch_multisheet_excel,
    build_category_excel,
    build_detail_with_ldc_source_excel,
    build_interswitch_excel,
    style_bp_badge,
)
from interswitch import (
    filter_interswitch_df,
    format_interswitch_filter_summary,
    get_cached_interswitch,
    run_interswitch_2tier,
    style_interswitch_df,
)
from ui_views import (
    open_avail_items_popup,
    open_batch_interswitch_preview_popup,
    open_bpr_drilldown_popup,
    render_exec_summary_dashboard,
    render_how_to_use_view,
    render_page_header_with_logo,
    render_trend_export_view,
    render_upload_view,
)

# ==============================================================================
# 1. PAGE CONFIG & GLOBAL CSS (WAJIB PALING ATAS)
# ==============================================================================
st.set_page_config(
    page_title="OT Replenishment System - UPA",
    page_icon=OT_LOGO_URL,
    layout="wide",
    initial_sidebar_state="expanded",
)
st.markdown(GLOBAL_CSS, unsafe_allow_html=True)

# ==============================================================================
# 2. INISIALISASI SESSION STATE & PENDING CROSS-FILTER (SEBELUM WIDGET)
# ==============================================================================
DEFAULTS = {
    "active_view": "Executive Summary",
    "inter_df": None,
    "cat_show_inter": False,
    "trend_export_payload": None,
    "ai_exec_state": None,
    "selected_bpr_date": None,
    "ms_lokasi": [],
    "ms_wilayah": [],
    "ms_depo": [],
    "ms_kelompok": [],
    "search_sku": "",
    "pending_search_sku": None,
    "top10_cf_origin": None,
    "top10_tbl_rev": 0,
    "trend_metric": "Komposisi BPR Color (%)",
    "trend_period": "7 Hari",
    "upload_feedback": None,
    "upload_authorized": False,
    "uploader_nonce": 0,
    "last_uploader_file_sig": None,
    "auto_slide_active": False,
    "auto_slide_idx": 0,
    "auto_slide_just_started": False,
    "browser_fs_action": None,
    "popup_trigger": False,
    "popup_color": None,
    "popup_scope_title": None,
    "popup_loc_groups": [],
    "popup_dests": [],
    "popup_ms_rev": 0,
    "popup_show_inter": False,
    "avail_popup_trigger": False,
    "avail_popup_show_inter": False,
    "batch_inter_popup_trigger": False,
    "inter_generated_date": None,
    "avail_popup_dest": None,
    "avail_popup_scope": None,
    "avail_popup_loc_groups": [],
    "avail_popup_mode": "under",
    "bar_chart_rev": 0,
    "avail_bar_rev": 0,
    "popup_chart_rev": 0,
}
for k, v in DEFAULTS.items():
    if k not in st.session_state:
        st.session_state[k] = v

if st.session_state.active_view not in MENU_ITEMS:
    st.session_state.active_view = "Executive Summary"

# Terapkan pending SKU cross-filter dari klik tabel Top 10 SEBELUM widget search_sku dirender
if st.session_state.pending_search_sku is not None:
    st.session_state.search_sku = st.session_state.pending_search_sku
    st.session_state.pending_search_sku = None

# ==============================================================================
# 3. MUAT KATALOG PARQUET DARI GOOGLE DRIVE
# ==============================================================================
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
    "Upload Data BPR", "Download Excel Tren BPR", "How To Use",
]
is_fullscreen_kiosk = is_exec_view and st.session_state.auto_slide_active

active_meta_header = (
    next((x for x in drive_catalog if x["bpr_date"] == st.session_state.selected_bpr_date), drive_catalog[0])
    if (drive_catalog and st.session_state.selected_bpr_date and not is_special_menu)
    else None
)

# ==============================================================================
# 4. FULL-SCREEN KIOSK CSS & BROWSER FULLSCREEN JS
# ==============================================================================
if is_fullscreen_kiosk:
    st.markdown(KIOSK_CSS, unsafe_allow_html=True)

if st.session_state.browser_fs_action == "enter":
    st.session_state.browser_fs_action = None
    components.html(
        """<script>
        try {
            const docEl = window.parent.document.documentElement;
            if (docEl && !window.parent.document.fullscreenElement) {
                if (docEl.requestFullscreen) docEl.requestFullscreen().catch(() => {});
                else if (docEl.webkitRequestFullscreen) docEl.webkitRequestFullscreen();
            }
        } catch (e) {}
        </script>""",
        height=0,
    )
elif st.session_state.browser_fs_action == "exit":
    st.session_state.browser_fs_action = None
    components.html(
        """<script>
        try {
            if (window.parent.document.fullscreenElement) {
                if (window.parent.document.exitFullscreen) window.parent.document.exitFullscreen().catch(() => {});
                else if (window.parent.document.webkitExitFullscreen) window.parent.document.webkitExitFullscreen();
            }
        } catch (e) {}
        </script>""",
        height=0,
    )

# ==============================================================================
# 5. SIDEBAR NAVIGASI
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
            st.session_state.avail_popup_trigger = False
            st.session_state.batch_inter_popup_trigger = False
            st.session_state.popup_dests = []
            st.session_state.popup_ms_rev += 1
            st.session_state.popup_chart_rev += 1
            st.session_state.popup_show_inter = False
            st.session_state.avail_popup_show_inter = False
            st.session_state.cat_show_inter = False
            if selected_menu != "Executive Summary":
                st.session_state.auto_slide_active = False
            st.rerun()

        st.divider()
        st.caption(f"Build: `{MODULE_VERSION}` • 7/7 modul sinkron")

# ==============================================================================
# 6. HEADER UTAMA + SUGGEST INTERSWITCH + AUTO-SLIDE + RESET FILTER
# ==============================================================================
if is_fullscreen_kiosk:
    col_title, col_slide = st.columns([4.8, 1.3])
    col_batch_inter = col_reset = None
elif is_exec_view:
    col_title, col_batch_inter, col_slide, col_reset = st.columns([3.35, 1.65, 1.05, 0.95])
else:
    col_title, col_reset = st.columns([5.2, 1.0])
    col_batch_inter = col_slide = None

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
        active_kel_tuple = tuple(sorted(str(k).strip() for k in st.session_state.ms_kelompok if str(k).strip()))
        active_sku_hdr = str(st.session_state.search_sku or "").strip()
        is_batch_filtered = bool(active_kel_tuple or active_sku_hdr)
        batch_xlsx_bytes = b""
        if active_meta_header is not None:
            try:
                batch_xlsx_bytes = build_batch_interswitch_multisheet_excel(
                    active_meta_header["id"],
                    active_meta_header["name"],
                    active_meta_header["modifiedTime"],
                    active_meta_header["bpr_date"],
                    sel_kelompok=active_kel_tuple,
                    sku_query=active_sku_hdr,
                    _schema_v=SCHEMA_VERSION,
                )
            except Exception:
                batch_xlsx_bytes = b""
        batch_flt_suffix = "_Filtered" if is_batch_filtered else ""
        batch_help_txt = "Download Excel Multi-Sheet DEPO UMUM: Jabodetabek, Jabar, Jateng, Jatim + Panduan & Logic Suggest (mengikuti filter Kelompok Item & SKU_ID aktif)"
        st.download_button(
            "📥 Suggest Interswitch",
            data=batch_xlsx_bytes,
            file_name=f"OT_Suggest_Interswitch_DEPO_UMUM_{st.session_state.selected_bpr_date or 'BPR'}{batch_flt_suffix}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
            disabled=(len(batch_xlsx_bytes) == 0),
            help=batch_help_txt,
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
                st.session_state.pending_search_sku = ""
                st.session_state.top10_cf_origin = None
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
            st.session_state.avail_popup_trigger = False
            st.session_state.batch_inter_popup_trigger = False
            st.session_state.popup_dests = []
            st.session_state.popup_ms_rev += 1
            st.session_state.popup_chart_rev += 1
            st.session_state.popup_show_inter = False
            st.session_state.avail_popup_show_inter = False
            st.session_state.cat_show_inter = False
            st.session_state.ai_exec_state = None
            st.session_state.ms_lokasi = []
            st.session_state.ms_wilayah = []
            st.session_state.ms_depo = []
            st.session_state.ms_kelompok = []
            st.session_state.pending_search_sku = ""
            st.session_state.top10_cf_origin = None
            st.session_state.inter_df = None
            st.session_state.inter_generated_date = None
            if available_dates:
                st.session_state.selected_bpr_date = available_dates[0]
            st.rerun()

# ==============================================================================
# 7. ROUTING HALAMAN KHUSUS VS HALAMAN ANALISIS UTAMA
# ==============================================================================
if st.session_state.active_view == "Upload Data BPR":
    render_upload_view(drive_catalog, drive_error_msg)

elif st.session_state.active_view == "Download Excel Tren BPR":
    render_trend_export_view(drive_catalog, available_dates, drive_error_msg)

elif st.session_state.active_view == "How To Use":
    render_how_to_use_view()

else:
    if drive_error_msg is not None or not drive_catalog or st.session_state.selected_bpr_date is None:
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
                    chosen_date = st.selectbox("📅 Tanggal Analisis", options=available_dates, index=curr_date_idx)
                    if chosen_date != st.session_state.selected_bpr_date:
                        st.session_state.selected_bpr_date = chosen_date
                        st.session_state.inter_df = None
                        st.session_state.inter_generated_date = None
                        st.session_state.cat_show_inter = False
                        st.session_state.ai_exec_state = None
                        st.rerun()
                else:
                    st.selectbox("📅 Tanggal Analisis", options=["Belum ada file"], disabled=True)

            extra_locs = (
                sorted(set(raw_loaded_df["_loc_group"].unique()) - set(LOC_GROUP_OPTIONS))
                if (not raw_loaded_df.empty and "_loc_group" in raw_loaded_df.columns)
                else []
            )
            all_loc_opts = LOC_GROUP_OPTIONS + extra_locs
            st.session_state.ms_lokasi = [x for x in st.session_state.ms_lokasi if x in all_loc_opts]

            with f_col2:
                st.multiselect("📍 Lokasi (Multi-Select)", options=all_loc_opts, key="ms_lokasi", placeholder="Semua Lokasi")
                effective_lokasi = st.session_state.ms_lokasi

            df_step1 = raw_loaded_df[raw_loaded_df["_loc_group"].isin(effective_lokasi)] if (not raw_loaded_df.empty and effective_lokasi) else raw_loaded_df
            wilayah_opts = sorted([w for w in df_step1["Wilayah"].unique() if str(w).strip() != ""]) if not df_step1.empty else []
            st.session_state.ms_wilayah = [w for w in st.session_state.ms_wilayah if w in wilayah_opts]
            with f_col3:
                st.multiselect("🗺️ Wilayah", options=wilayah_opts, key="ms_wilayah", placeholder="Semua Wilayah")

            df_step2 = df_step1[df_step1["Wilayah"].isin(st.session_state.ms_wilayah)] if (not df_step1.empty and st.session_state.ms_wilayah) else df_step1
            depo_opts = sorted([d for d in df_step2["Destination"].unique() if str(d).strip() != ""]) if not df_step2.empty else []
            st.session_state.ms_depo = [d for d in st.session_state.ms_depo if d in depo_opts]
            with f_col4:
                st.multiselect("🏢 Depo / Destination", options=depo_opts, key="ms_depo", placeholder="Semua Depo")

            df_step3 = df_step2[df_step2["Destination"].isin(st.session_state.ms_depo)] if (not df_step2.empty and st.session_state.ms_depo) else df_step2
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
                st.multiselect("📦 Kelompok Item (Multi-Select)", options=kelompok_opts, key="ms_kelompok", placeholder="Semua Kelompok Item")
            with f2_col2:
                st.text_input("🔍 Kode Item (SKU_ID)", key="search_sku", placeholder="Cari Kode Item / SKU_ID (pisahkan koma jika >1)...")

            # Auto-clear badge cross-filter jika search bar dikosongkan manual
            if st.session_state.top10_cf_origin and not str(st.session_state.search_sku or "").strip():
                st.session_state.top10_cf_origin = None

            if st.session_state.top10_cf_origin:
                cf_c1, cf_c2 = st.columns([4.4, 1.0])
                with cf_c1:
                    st.markdown(
                        f"<div class='cf-banner'>🔗 Cross-Filter Aktif dari Tabel: {st.session_state.top10_cf_origin}</div>",
                        unsafe_allow_html=True,
                    )
                with cf_c2:
                    if st.button("✖️ Lepas SKU", use_container_width=True, key="btn_clear_top10_cf"):
                        st.session_state.pending_search_sku = ""
                        st.session_state.top10_cf_origin = None
                        st.session_state.top10_tbl_rev += 1
                        st.session_state.ai_exec_state = None
                        st.rerun()

            if drive_error_msg is not None:
                st.warning(f"Koneksi Google Drive belum memuat file ({drive_error_msg}). Tampilan dalam mode kosong (*blank*).")
            elif active_meta is None:
                st.info("Belum ada file Parquet BPR di Google Drive Source Folder. Silakan buka menu **Upload Data BPR** di sidebar untuk mengunggah file Excel.")
            else:
                loc_txt = ", ".join(effective_lokasi) if effective_lokasi else "Semua Lokasi"
                flt_note_bar = format_interswitch_filter_summary(
                    sel_kelompok=st.session_state.ms_kelompok,
                    sku_query=st.session_state.search_sku,
                )
                extra_flt_txt = f" • Filter Produk: **`{flt_note_bar}`**" if flt_note_bar else ""
                info_msg = (
                    f"Menampilkan Tanggal Analisis **`{active_meta['bpr_date']}`** • Sumber: **`{active_meta['name']}`** "
                    f"({len(raw_loaded_df):,} baris, Sheet: `{sheet_name}`) • Filter Lokasi: **`{loc_txt}`**{extra_flt_txt}."
                )
                if is_exec_view:
                    info_c1, info_c2 = st.columns([4.15, 1.3])
                    with info_c1:
                        st.info(info_msg)
                    with info_c2:
                        if st.button(
                            "👀 Preview Interswitch",
                            use_container_width=True,
                            key="btn_preview_batch_inter",
                            help="Lihat preview 4 area Suggest Interswitch DEPO UMUM sesuai filter Kelompok Item & SKU_ID sebelum download Excel",
                        ):
                            st.session_state.batch_inter_popup_trigger = True
                            st.session_state.popup_trigger = False
                            st.session_state.avail_popup_trigger = False
                            st.rerun()
                else:
                    st.info(info_msg)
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

    # ==========================================================================
    # TRIGGER POP-UP (MAKSIMAL 1 DIALOG PER RERUN)
    # ==========================================================================
    popup_is_showing = False
    if st.session_state.popup_trigger and st.session_state.popup_color and st.session_state.popup_scope_title:
        st.session_state.popup_trigger = False
        st.session_state.avail_popup_trigger = False
        st.session_state.batch_inter_popup_trigger = False
        popup_is_showing = True
        open_bpr_drilldown_popup(
            df_scope=df,
            active_meta_info=active_meta,
            df_full_all=raw_loaded_df,
            active_color=st.session_state.popup_color,
            scope_title=st.session_state.popup_scope_title,
            loc_groups=st.session_state.popup_loc_groups,
            bpr_date=st.session_state.selected_bpr_date or "-",
            sel_lokasi=effective_lokasi,
            sel_wilayah=[] if is_fullscreen_kiosk else st.session_state.ms_wilayah,
            sel_depo=[] if is_fullscreen_kiosk else st.session_state.ms_depo,
            sel_kelompok=[] if is_fullscreen_kiosk else st.session_state.ms_kelompok,
            sku_query="" if is_fullscreen_kiosk else st.session_state.search_sku,
        )
    elif st.session_state.avail_popup_trigger and st.session_state.avail_popup_dest and st.session_state.avail_popup_scope:
        st.session_state.avail_popup_trigger = False
        st.session_state.batch_inter_popup_trigger = False
        popup_is_showing = True
        open_avail_items_popup(
            df_scope=df,
            df_full_all=raw_loaded_df,
            active_meta_info=active_meta,
            selected_dest=st.session_state.avail_popup_dest,
            scope_title=st.session_state.avail_popup_scope,
            loc_groups=st.session_state.avail_popup_loc_groups,
            mode=st.session_state.avail_popup_mode,
            bpr_date=st.session_state.selected_bpr_date or "-",
            sel_kelompok=[] if is_fullscreen_kiosk else st.session_state.ms_kelompok,
            sku_query="" if is_fullscreen_kiosk else st.session_state.search_sku,
        )
    elif st.session_state.batch_inter_popup_trigger:
        st.session_state.batch_inter_popup_trigger = False
        popup_is_showing = True
        open_batch_interswitch_preview_popup(
            active_meta_info=active_meta,
            raw_full_df=raw_loaded_df,
            bpr_date=st.session_state.selected_bpr_date or "-",
            sel_kelompok=[] if is_fullscreen_kiosk else st.session_state.ms_kelompok,
            sku_query="" if is_fullscreen_kiosk else st.session_state.search_sku,
        )

    # ==========================================================================
    # VIEW 1: EXECUTIVE SUMMARY
    # ==========================================================================
    if st.session_state.active_view == "Executive Summary":
        if is_fullscreen_kiosk and not popup_is_showing and hasattr(st, "fragment"):
            @st.fragment(run_every=SLIDE_INTERVAL_SEC)
            def _exec_kiosk_slideshow_fragment():
                if st.session_state.get("auto_slide_just_started", False):
                    st.session_state.auto_slide_just_started = False
                else:
                    st.session_state.auto_slide_idx = (st.session_state.get("auto_slide_idx", 0) + 1) % len(SLIDE_SEQUENCE)

                curr_idx = st.session_state.auto_slide_idx % len(SLIDE_SEQUENCE)
                curr_label = SLIDE_SEQUENCE[curr_idx]
                curr_loc_filter = [] if curr_label == "ALL" else [curr_label]

                st.markdown(
                    f"<div class='slide-banner'>🖥️ Full Screen Auto-Slide: Menampilkan <b>{curr_label}</b> ({curr_idx + 1} / {len(SLIDE_SEQUENCE)})</div>",
                    unsafe_allow_html=True,
                )
                slide_df = apply_all_cross_filters(raw_loaded_df, curr_loc_filter, [], [], [], "")
                render_exec_summary_dashboard(
                    scope_df=slide_df,
                    raw_loaded_df=raw_loaded_df,
                    drive_catalog=drive_catalog,
                    active_meta=active_meta,
                    loc_list=curr_loc_filter,
                    wil_list=[], depo_list=[], kel_list=[], sku_q="",
                    key_suffix="_kiosk",
                    slideshow_mode=True,
                    curr_slide_label=curr_label,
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
                scope_df=df, raw_loaded_df=raw_loaded_df, drive_catalog=drive_catalog, active_meta=active_meta,
                loc_list=curr_loc_filter, wil_list=[], depo_list=[], kel_list=[], sku_q="",
                key_suffix="_kiosk_fb", slideshow_mode=True, curr_slide_label=curr_label,
            )
            time.sleep(SLIDE_INTERVAL_SEC)
            st.session_state.auto_slide_idx = (st.session_state.auto_slide_idx + 1) % len(SLIDE_SEQUENCE)
            st.rerun()

        else:
            slide_lbl = SLIDE_SEQUENCE[st.session_state.auto_slide_idx % len(SLIDE_SEQUENCE)] if is_fullscreen_kiosk else "ALL"
            if is_fullscreen_kiosk:
                curr_idx = st.session_state.auto_slide_idx % len(SLIDE_SEQUENCE)
                st.markdown(
                    f"<div class='slide-banner'>⏸️ Auto-Slide Dijeda Sementara (Pop-up Terbuka): <b>{slide_lbl}</b> ({curr_idx + 1} / {len(SLIDE_SEQUENCE)})</div>",
                    unsafe_allow_html=True,
                )
            render_exec_summary_dashboard(
                scope_df=df,
                raw_loaded_df=raw_loaded_df,
                drive_catalog=drive_catalog,
                active_meta=active_meta,
                loc_list=effective_lokasi,
                wil_list=[] if is_fullscreen_kiosk else st.session_state.ms_wilayah,
                depo_list=[] if is_fullscreen_kiosk else st.session_state.ms_depo,
                kel_list=[] if is_fullscreen_kiosk else st.session_state.ms_kelompok,
                sku_q="" if is_fullscreen_kiosk else st.session_state.search_sku,
                key_suffix="",
                slideshow_mode=is_fullscreen_kiosk,
                curr_slide_label=slide_lbl,
            )

    # ==========================================================================
    # VIEW 2-6: CATEGORY VIEWS
    # ==========================================================================
    elif st.session_state.active_view in [
        "Shortage Stock", "On Stock", "Excess Stock", "Undefined Stock", "Discontinuing Stock",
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
                top_c1, top_c2, top_c3 = st.columns([3.2, 1.35, 1.25])
            else:
                top_c1, top_c3 = st.columns([4.4, 1.25])
                top_c2 = None

            with top_c1:
                st.markdown(info_str)
            if top_c2 is not None:
                with top_c2:
                    if st.button("⚡ Generate Interswitch", type="primary", use_container_width=True, disabled=raw_loaded_df.empty, key=f"btn_gen_inter_{view_name}"):
                        st.session_state.cat_show_inter = True
            with top_c3:
                slug = view_name.lower().split()[0]
                st.download_button(
                    "📥 Export + Stok LDC",
                    data=build_detail_with_ldc_source_excel(
                        cat_df, raw_loaded_df,
                        title_label=f"{view_name}",
                        bpr_date=st.session_state.selected_bpr_date or "-",
                    ),
                    file_name=f"OT_{slug}_stock_LDC_Source.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="secondary" if supports_interswitch else "primary",
                    use_container_width=True,
                    disabled=cat_df.empty,
                )

            if cat_df.empty:
                disp_cat = pd.DataFrame(columns=[
                    "SKU", "SKU Name", "Kelompok Item", "Group Item", "Norm (KRT)", "Stock (KRT)",
                    "Physical BP", "GIT Transfer (KRT)", "Location Type", "Destination", "Source",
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
                    "Source": cat_df["Source"],
                })
                st.dataframe(style_bp_badge(disp_cat, "Physical BP", cat_df["_color"]), hide_index=True, use_container_width=True, height=460)

        if supports_interswitch and st.session_state.cat_show_inter:
            with st.container(border=True):
                all_inter = (
                    get_cached_interswitch(
                        active_meta["id"], active_meta["name"], active_meta["modifiedTime"], _schema_v=SCHEMA_VERSION
                    )
                    if active_meta is not None
                    else run_interswitch_2tier(raw_loaded_df)
                )
                scope_label = ", ".join(st.session_state.ms_depo or st.session_state.ms_wilayah or effective_lokasi) or view_name

                if all_inter.empty or cat_df.empty:
                    st.info(f"Tidak ditemukan rekomendasi transfer Depo-to-Depo untuk {scope_label}")
                else:
                    depo_cat = cat_df[cat_df["Location_Type"].str.upper() == "DEPO"]
                    target_dests = set(depo_cat["Destination"].unique())
                    target_skus = set(
                        depo_cat["SKU_ID"].fillna("").astype(str).str.strip().str.upper().unique()
                    )
                    inter_base = filter_interswitch_df(
                        all_inter,
                        sel_kelompok=st.session_state.ms_kelompok,
                        sku_query=st.session_state.search_sku,
                        raw_full_df=raw_loaded_df,
                    )
                    if not inter_base.empty:
                        sku_u_col = inter_base["SKU"].fillna("").astype(str).str.strip().str.upper()
                        if view_name == "Shortage Stock":
                            inter_base = inter_base[
                                inter_base["Depo Tujuan"].isin(target_dests) & sku_u_col.isin(target_skus)
                            ].copy()
                        else:
                            inter_base = inter_base[
                                inter_base["Depo Pengirim"].isin(target_dests) & sku_u_col.isin(target_skus)
                            ].copy()

                    if inter_base.empty:
                        st.info(f"Tidak ditemukan rekomendasi transfer Depo-to-Depo untuk {scope_label}")
                    else:
                        ih1, ih2, ih3 = st.columns([2.6, 1.4, 1.15])
                        with ih2:
                            tipe_cat_filter = st.selectbox(
                                "Filter Tipe Wilayah",
                                options=["Semua Tipe Wilayah", "Wilayah yang Sama", "Beda Wilayah (1 Provinsi)"],
                                label_visibility="collapsed",
                                key=f"sel_tipe_inter_{view_name}",
                            )
                        # Filter Tipe Wilayah diterapkan SEBELUM preview & download Excel agar 100% sinkron
                        inter_filtered = filter_interswitch_df(inter_base, tipe_wilayah=tipe_cat_filter)
                        cnt_same = int((inter_filtered["Tipe Wilayah"] == "Wilayah yang Sama").sum()) if not inter_filtered.empty else 0
                        cnt_prov = int((inter_filtered["Tipe Wilayah"] == "Beda Wilayah (1 Provinsi)").sum()) if not inter_filtered.empty else 0
                        flt_cat_sum = format_interswitch_filter_summary(
                            sel_kelompok=st.session_state.ms_kelompok,
                            sku_query=st.session_state.search_sku,
                            tipe_wilayah=tipe_cat_filter,
                        )
                        with ih1:
                            st.markdown("**Rekomendasi Interswitch**")
                            flt_cap = f" • {flt_cat_sum}" if flt_cat_sum else ""
                            st.caption(
                                f"**{len(inter_filtered):,} rekomendasi** • **{cnt_same:,}** Wilayah yang Sama • **{cnt_prov:,}** Beda Wilayah (1 Provinsi){flt_cap}"
                            )
                        with ih3:
                            slug_v = view_name.lower().split()[0]
                            xl_sub_cat = (
                                f"INTERSWITCH {view_name.upper()} • Tanggal BPR: {st.session_state.selected_bpr_date or '-'}"
                                + (f" • Group: {selected_group}" if selected_group != "All Groups" else "")
                                + (f" • {flt_cat_sum}" if flt_cat_sum else "")
                            )
                            st.download_button(
                                "📥 Export Interswitch",
                                data=build_interswitch_excel(inter_filtered, sub_title=xl_sub_cat),
                                file_name=f"OT_Interswitch_{slug_v}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                type="primary",
                                use_container_width=True,
                                disabled=inter_filtered.empty,
                                key=f"dl_cat_inter_{view_name}",
                            )
                        if inter_filtered.empty:
                            st.info("Tidak ada baris yang cocok dengan filter Tipe Wilayah tersebut.")
                        else:
                            st.dataframe(style_interswitch_df(inter_filtered), hide_index=True, use_container_width=True, height=420)

    # ==========================================================================
    # VIEW 7: INTERSWITCH RECOMMENDATION (AKTIF JIKA SAKLAR = TRUE)
    # ==========================================================================
    elif st.session_state.active_view == "Interswitch Recommendation":
        with st.container(border=True):
            ic1, ic2, ic3 = st.columns([3.5, 1, 1.2])
            with ic1:
                st.markdown("**Rekomendasi Interswitch**")
                st.caption("Simulasi Depo ke Depo: **Prioritas 1** Wilayah yang Sama, **Prioritas 2** Beda Wilayah (1 Provinsi). Otomatis mengikuti filter global Lokasi, Wilayah, Depo, Kelompok Item & SKU_ID.")
            with ic2:
                if st.button("⚡ Generate", type="primary", use_container_width=True, disabled=raw_loaded_df.empty):
                    full_inter = (
                        get_cached_interswitch(
                            active_meta["id"], active_meta["name"], active_meta["modifiedTime"], _schema_v=SCHEMA_VERSION
                        )
                        if active_meta is not None
                        else run_interswitch_2tier(raw_loaded_df)
                    )
                    st.session_state.inter_df = full_inter
                    st.session_state.inter_generated_date = st.session_state.selected_bpr_date

            has_inter = (
                st.session_state.inter_df is not None
                and st.session_state.inter_generated_date == st.session_state.selected_bpr_date
            )
            idf_shown = pd.DataFrame()
            tipe_filter = "Semua Tipe Wilayah"

            if not has_inter:
                st.info("Klik tombol **Generate** untuk menghitung simulasi Interswitch." if not raw_loaded_df.empty else "Belum ada data BPR.")
            else:
                f_inter1, f_inter2 = st.columns([3.2, 1.8])
                with f_inter2:
                    tipe_filter = st.selectbox(
                        "Filter Tipe Wilayah",
                        options=["Semua Tipe Wilayah", "Wilayah yang Sama", "Beda Wilayah (1 Provinsi)"],
                        label_visibility="collapsed",
                        key="sel_tipe_inter_standalone",
                    )
                # Filter dinamis SELALU diterapkan ke preview & Excel agar 100% sinkron
                idf_shown = filter_interswitch_df(
                    st.session_state.inter_df,
                    sel_lokasi=effective_lokasi,
                    sel_wilayah=st.session_state.ms_wilayah,
                    sel_depo=st.session_state.ms_depo,
                    sel_kelompok=st.session_state.ms_kelompok,
                    sku_query=st.session_state.search_sku,
                    tipe_wilayah=tipe_filter,
                    raw_full_df=raw_loaded_df,
                )
                cnt_same = int((idf_shown["Tipe Wilayah"] == "Wilayah yang Sama").sum()) if not idf_shown.empty else 0
                cnt_prov = int((idf_shown["Tipe Wilayah"] == "Beda Wilayah (1 Provinsi)").sum()) if not idf_shown.empty else 0
                flt_sa_sum = format_interswitch_filter_summary(
                    sel_wilayah=st.session_state.ms_wilayah,
                    sel_depo=st.session_state.ms_depo,
                    sel_kelompok=st.session_state.ms_kelompok,
                    sku_query=st.session_state.search_sku,
                    tipe_wilayah=tipe_filter,
                )
                with f_inter1:
                    if idf_shown.empty:
                        st.warning(f"Tidak ditemukan rekomendasi transfer Depo-to-Depo ({flt_sa_sum or 'filter aktif'}).")
                    else:
                        suf_txt = f" • {flt_sa_sum}" if flt_sa_sum else ""
                        st.success(f"**{len(idf_shown):,} rekomendasi** • **{cnt_same:,}** Wilayah yang Sama • **{cnt_prov:,}** Beda Wilayah (1 Provinsi){suf_txt}.")

            with ic3:
                if has_inter and not idf_shown.empty:
                    flt_sa_xl = format_interswitch_filter_summary(
                        sel_wilayah=st.session_state.ms_wilayah,
                        sel_depo=st.session_state.ms_depo,
                        sel_kelompok=st.session_state.ms_kelompok,
                        sku_query=st.session_state.search_sku,
                        tipe_wilayah=tipe_filter,
                    )
                    xl_sub_sa = (
                        f"INTERSWITCH RECOMMENDATION • Tanggal BPR: {st.session_state.selected_bpr_date or '-'}"
                        + (f" • {flt_sa_xl}" if flt_sa_xl else "")
                    )
                    st.download_button(
                        "📥 Export Excel",
                        data=build_interswitch_excel(idf_shown, sub_title=xl_sub_sa),
                        file_name="OT_Interswitch_Recommendation_Styled.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )

            if has_inter and not idf_shown.empty:
                st.dataframe(style_interswitch_df(idf_shown), hide_index=True, use_container_width=True, height=520)

    # ==========================================================================
    # VIEW 8: UNKNOWN DATA
    # ==========================================================================
    elif st.session_state.active_view == "Unknown Data":
        known_loc = {"LDC", "Depo", "Agen", "LDC-PPI", "MT", "LDC-LP", "LDC-KP", "Plant"}
        known_colors = {
            "Black", "Green", "Yellow", "Red", "Blue",
            "LightBrown", "Brown", "DarkGrey", "Tosca", "Moss", "Hijau Lumut",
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
                st.caption(f"**{len(unk_df):,} baris perlu pemeriksaan.** Baris Norm = 0 dan Stock = 0 dikecualikan. Unit KRT dan PCS sama-sama valid.")
            with uc2:
                st.download_button(
                    "📥 Export to Excel",
                    data=build_category_excel(unk_df),
                    file_name="OT_Unknown_Data.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary", use_container_width=True, disabled=unk_df.empty,
                )

            if unk_df.empty:
                st.dataframe(pd.DataFrame(columns=["SKU", "SKU Name", "Kelompok Item", "Group Item", "Norm (KRT)", "Stock (KRT)", "Physical BP", "GIT Transfer (KRT)", "Location Type", "Destination", "Reason"]), hide_index=True, use_container_width=True, height=520)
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
                st.dataframe(style_bp_badge(disp_unk, "Physical BP", unk_df["_color"]), hide_index=True, use_container_width=True, height=520)
