"""Komponen UI, grafik interaktif, pop-up drill-down, Upload, Export Tren, dan How To Use."""

MODULE_VERSION = "v24_sync_all_modules"

import io
import re
from datetime import datetime

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from ai_summary import build_ai_executive_prompt, generate_gemini_summary_cached
from config import (
    BATCH_INTERSWITCH_SHEETS,
    COLORS,
    DEPO_AGEN_GROUPS,
    DEPO_KPI_GROUPS,
    FONTS,
    LABEL,
    LDA_GROUPS,
    LDC_GROUPS,
    ORDER,
    OT_LOGO_URL,
    SCHEMA_VERSION,
    get_expected_upload_password,
)
from data_service import (
    bp_color_calc,
    build_trend_df,
    compute_bpr_content_fingerprint,
    convert_df_to_parquet_bytes,
    create_empty_bpr_df,
    enrich_with_ldc_source_stock,
    ensure_bpr_schema,
    extract_bpr_date_label,
    extract_folder_id,
    get_avail_css_class,
    inspect_uploaded_excel_cached,
    list_bpr_parquet_catalog,
    load_bpr_file_by_id,
    match_sku_search,
    normalize_wilayah_key,
    parse_excel_or_csv_buffer,
    standardize_bpr_dataframe,
    upload_parquet_to_drive,
)
from excel_export import (
    build_batch_interswitch_multisheet_excel,
    build_category_excel,
    build_detail_with_ldc_source_excel,
    build_detail_with_ldc_source_excel_cached,
    build_interswitch_excel,
    build_trend_export_excel,
    style_bp_badge,
    style_bp_badge_multi,
)
from interswitch import (
    filter_interswitch_df,
    format_interswitch_display_df,
    format_interswitch_filter_summary,
    get_cached_interswitch,
    get_cached_interswitch_depo_umum,
    run_interswitch_2tier,
    style_interswitch_df,
)


def render_page_header_with_logo(title_text: str, subtitle_text: str):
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
    try:
        st.rerun(scope="app")
    except TypeError:
        st.rerun()


def _rerun_dialog(reopen_flag_key: str | None = None):
    """Rerun khusus di dalam @st.dialog agar pop-up tetap terbuka."""
    try:
        st.rerun(scope="fragment")
    except Exception:
        if reopen_flag_key:
            st.session_state[reopen_flag_key] = True
        st.rerun()


def _extract_plotly_selected_dests(event, valid_dests_ordered: list) -> list:
    """Ekstrak nama Destination yang diklik dari event selection Plotly secara aman di semua versi Streamlit."""
    if not event:
        return []
    sel = getattr(event, "selection", None)
    if sel is None and isinstance(event, dict):
        sel = event.get("selection")
    if not sel:
        return []
    pts = sel.get("points") if isinstance(sel, dict) else getattr(sel, "points", None)
    if not pts:
        return []

    valid_set = set(valid_dests_ordered)
    found = []
    for pt in pts:
        dest_val = None
        cd = pt.get("customdata")
        if isinstance(cd, str) and cd in valid_set:
            dest_val = cd
        elif isinstance(cd, (list, tuple)) and len(cd) > 0 and str(cd[0]) in valid_set:
            dest_val = str(cd[0])

        if dest_val is None:
            for k_name in ("y", "label"):
                v = pt.get(k_name)
                if v is not None and str(v) in valid_set:
                    dest_val = str(v)
                    break

        if dest_val is None:
            for idx_key in ("point_index", "point_number", "pointIndex", "pointNumber"):
                idx_v = pt.get(idx_key)
                if isinstance(idx_v, (int, np.integer)) and 0 <= int(idx_v) < len(valid_dests_ordered):
                    dest_val = str(valid_dests_ordered[int(idx_v)])
                    break

        if dest_val and dest_val not in found:
            found.append(dest_val)
    return found


def _format_enriched_detail_df(enriched_df: pd.DataFrame, unique_src_codes: list, is_disc: bool = False):
    """Menyusun DataFrame display untuk tabel pop-up beserta kolom Source, Stock LDC Source, dan warna % Avb persis BPR."""
    single_code = unique_src_codes[0] if len(unique_src_codes) == 1 else None
    stock_src_col = f"Stock {single_code} (KRT)" if single_code else "Stock LDC Source (KRT)"
    avb_src_col = f"% Avb {single_code}" if single_code else "% Avb LDC Source"

    bp_col = (
        "[PO]"
        if is_disc
        else np.where(enriched_df["_color"] == "Moss", "[PO]", enriched_df["_bp_pct"])
    )

    src_avb_colors = pd.Series(
        [
            bp_color_calc(float(st_v), float(nm_v))
            if (pd.notna(st_v) and pd.notna(nm_v) and (nm_v > 0 or st_v > 0))
            else ""
            for st_v, nm_v in zip(enriched_df["_src_ldc_stock"], enriched_df["_src_ldc_norm"])
        ],
        index=enriched_df.index,
    )

    disp = pd.DataFrame({
        "SKU": enriched_df["SKU_ID"],
        "SKU Name": enriched_df["SKU_Desc"],
        "Kelompok Item": enriched_df["Kelompok Item"] if "Kelompok Item" in enriched_df.columns else "",
        "Group Item": enriched_df["Group Item"],
        "Norm (KRT)": enriched_df["Norm"].map(lambda x: f"{x:,.0f}"),
        "Stock (KRT)": enriched_df["Stock"].map(lambda x: f"{x:,.0f}"),
        "GIT Transfer (KRT)": enriched_df["GIT Transfer"].map(lambda x: f"{x:,.0f}"),
        "% Avb": bp_col,
        "Location Type": enriched_df["Location_Type"],
        "Destination": enriched_df["Destination"],
        "Source": enriched_df["Source"],
        stock_src_col: enriched_df["_src_ldc_stock"].map(lambda x: f"{x:,.0f}" if pd.notna(x) else "-"),
        avb_src_col: enriched_df["_src_ldc_avb"].map(lambda x: f"{x:.1f}%" if pd.notna(x) else "-"),
    })
    return disp, stock_src_col, avb_src_col, src_avb_colors


# ==============================================================================
# POP-UP 1: DRILL-DOWN BPR COLOR (MULTI-SELECT DEPO + SYNC DETAIL & INTERSWITCH)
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
    sel_lokasi: list | tuple = (),
    sel_wilayah: list | tuple = (),
    sel_depo: list | tuple = (),
    sel_kelompok: list | tuple = (),
    sku_query: str = "",
):
    color_label = LABEL.get(active_color, active_color)
    loc_upper = scope_title.upper()
    loc_slug = re.sub(r"[^a-zA-Z0-9]+", "_", loc_upper).strip("_")
    color_slug = re.sub(r"[^a-zA-Z0-9]+", "_", color_label).strip("_")
    is_disc = active_color == "Moss"

    sub_df = df_scope[
        (~df_scope["_excluded"])
        & (df_scope["_color"] == active_color)
        & (df_scope["_loc_group"].isin(loc_groups))
    ].copy()

    if sub_df.empty:
        st.markdown(f"### Top 10 {loc_upper} — Status `{color_label}` (`{bpr_date}`)")
        st.info(f"Tidak ditemukan data {loc_upper} untuk warna `{color_label}` pada filter saat ini.")
        return

    # Hitung SELURUH lokasi yang memiliki warna BPR ini (jangan dipotong Top 10!)
    sub_df["_dest_clean"] = sub_df["Destination"].replace("", "(Blank)")
    all_dest_counts = (
        sub_df.groupby("_dest_clean", as_index=False)
        .size()
        .rename(columns={"_dest_clean": "Destination", "size": "Titik"})
        .sort_values(["Titik", "Destination"], ascending=[False, True])
        .reset_index(drop=True)
    )
    total_loc_pts = int(all_dest_counts["Titik"].sum())
    all_dest_counts["Pct"] = (all_dest_counts["Titik"] / total_loc_pts * 100.0) if total_loc_pts > 0 else 0.0
    all_dest_counts["LabelText"] = all_dest_counts.apply(
        lambda r: f"{r['Pct']:.1f}% | {int(r['Titik']):,}", axis=1
    )
    all_color_dests = all_dest_counts["Destination"].tolist()
    all_dest_set = set(all_color_dests)
    dest_counts = all_dest_counts.head(10).reset_index(drop=True)

    # Sinkronkan & validasi multi-select pilihan lokasi dari session state
    raw_sel = list(st.session_state.get("popup_dests", []) or [])
    selected_dests = [d for d in raw_sel if d in all_dest_set]
    if selected_dests != raw_sel:
        st.session_state.popup_dests = selected_dests

    # Tentukan subset data aktif:
    # - Jika >= 1 lokasi dipilih -> HANYA lokasi yang dipilih
    # - Jika TIDAK ada lokasi dipilih -> SEMUA lokasi sesuai BPR color yang diklik (bukan hanya Top 10!)
    has_sel = len(selected_dests) > 0
    if has_sel:
        target_dests = set(selected_dests)
        target_df = sub_df[sub_df["_dest_clean"].isin(target_dests)].copy()
        scope_desc_lbl = (
            selected_dests[0]
            if len(selected_dests) == 1
            else f"{len(selected_dests)} Lokasi Terpilih"
        )
        dl_btn_lbl = f"📥 Detail ({len(selected_dests)} Lok) + LDC"
        file_dest_tag = (
            re.sub(r"[^a-zA-Z0-9]+", "_", selected_dests[0]).strip("_")
            if len(selected_dests) == 1
            else f"{len(selected_dests)}_Lokasi"
        )
    else:
        target_dests = all_dest_set
        target_df = sub_df.copy()
        scope_desc_lbl = f"Semua {loc_upper} ({len(all_color_dests):,} lokasi)"
        dl_btn_lbl = "📥 Detail Semua + LDC"
        file_dest_tag = "ALL"

    # Build Excel bytes (ter-cache agar klik bar / multi-select cepat & hemat RAM)
    if active_meta_info is not None:
        detail_xlsx_bytes = build_detail_with_ldc_source_excel_cached(
            active_meta_info["id"],
            active_meta_info["name"],
            active_meta_info["modifiedTime"],
            bpr_date,
            loc_groups=tuple(loc_groups),
            active_color=active_color,
            sel_dests=tuple(sorted(selected_dests)),
            sel_lokasi=tuple(sorted(sel_lokasi)) if sel_lokasi else (),
            sel_wilayah=tuple(sorted(sel_wilayah)) if sel_wilayah else (),
            sel_depo=tuple(sorted(sel_depo)) if sel_depo else (),
            sel_kelompok=tuple(sorted(sel_kelompok)) if sel_kelompok else (),
            sku_query=str(sku_query or "").strip(),
            title_label=f"Detail {color_label} - {scope_desc_lbl}",
            include_ldc_matrix=True,
            _schema_v=SCHEMA_VERSION,
        )
    else:
        detail_xlsx_bytes = build_detail_with_ldc_source_excel(
            target_df,
            df_full_all,
            title_label=f"Detail {color_label} - {scope_desc_lbl}",
            bpr_date=bpr_date,
            include_ldc_matrix=True,
        )

    # Baris Header Pop-up + Tombol Aksi (Detail + LDC, Interswitch toggle, Reset)
    if has_sel:
        hdr1, hdr2, hdr3, hdr4 = st.columns([2.35, 1.55, 1.25, 0.85])
    else:
        hdr1, hdr2, hdr3 = st.columns([2.85, 1.7, 1.35])
        hdr4 = None

    with hdr1:
        st.markdown(f"### {loc_upper} — `{color_label}` (`{bpr_date}`)")
        st.caption(
            f"**{len(target_df):,} baris** • Scope aktif: **{scope_desc_lbl}** "
            f"(dari total {len(sub_df):,} baris / {len(all_color_dests):,} lokasi warna `{color_label}`)."
        )
    with hdr2:
        st.download_button(
            dl_btn_lbl,
            data=detail_xlsx_bytes,
            file_name=f"OT_Detail_{loc_slug}_{color_slug}_{file_dest_tag}_{bpr_date}_LDC_Source.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
            disabled=target_df.empty,
            key=f"dl_popup_detail_ldc_{loc_slug}_{color_slug}_{file_dest_tag}",
            help="Jika lokasi dipilih, hanya export lokasi terpilih. Jika tidak ada yang dipilih, export semua lokasi sesuai warna BPR ini lengkap dengan kolom Stok LDC Source.",
        )
    with hdr3:
        inter_btn_txt = "✖️ Tutup Interswitch" if st.session_state.popup_show_inter else "⚡ Interswitch"
        if st.button(inter_btn_txt, use_container_width=True, key="btn_popup_inter"):
            st.session_state.popup_show_inter = not st.session_state.popup_show_inter
            _rerun_dialog("popup_trigger")
    if hdr4 is not None:
        with hdr4:
            if st.button("🔄 Reset", use_container_width=True, key="btn_popup_reset"):
                st.session_state.popup_dests = []
                st.session_state.popup_chart_rev += 1
                st.session_state.popup_ms_rev += 1
                _rerun_dialog("popup_trigger")

    # Bar Chart Top 10 (klik 1 batang untuk toggle tambah/hapus ke multi-select)
    max_d = int(dest_counts["Titik"].max()) if not dest_counts.empty else 0
    bar_fill = COLORS.get(active_color, "#0284C7")
    bar_heights = max(240, len(dest_counts) * 32 + 42)
    bar_colors = (
        [
            bar_fill if d in target_dests else "rgba(148, 163, 184, 0.35)"
            for d in dest_counts["Destination"]
        ]
        if has_sel
        else [bar_fill] * len(dest_counts)
    )

    fig_dest = go.Figure(
        data=[
            go.Bar(
                x=dest_counts["Titik"],
                y=dest_counts["Destination"],
                orientation="h",
                text=dest_counts["LabelText"],
                textposition="outside",
                cliponaxis=False,
                customdata=dest_counts["Destination"].tolist(),
                marker=dict(
                    color=bar_colors,
                    line=dict(color="rgba(128,128,128,0.5)", width=1),
                ),
                hovertemplate=(
                    f"<b>%{{y}}</b><br>Kontribusi {color_label}: %{{text}}<br>"
                    "<i>Klik untuk pilih / lepas lokasi (multi-select)</i><extra></extra>"
                ),
            )
        ]
    )
    fig_dest.update_layout(
        showlegend=False,
        clickmode="event+select",
        hovermode="closest",
        margin=dict(t=8, b=8, l=10, r=95),
        height=bar_heights,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        xaxis=dict(
            range=[0, max_d * 1.32 if max_d > 0 else 10],
            showgrid=False,
            zeroline=False,
            fixedrange=True,
        ),
        yaxis=dict(
            autorange="reversed",
            showgrid=False,
            fixedrange=True,
        ),
    )

    dest_event = st.plotly_chart(
        fig_dest,
        use_container_width=True,
        key=f"popup_dest_bar_{loc_slug}_{color_slug}_{st.session_state.popup_chart_rev}",
        on_select="rerun",
        selection_mode="points",
    )

    clicked_list = _extract_plotly_selected_dests(dest_event, dest_counts["Destination"].tolist())
    if clicked_list:
        new_sel = list(selected_dests)
        if len(clicked_list) == 1:
            one_d = clicked_list[0]
            if one_d in new_sel:
                new_sel.remove(one_d)
            else:
                new_sel.append(one_d)
        else:
            for d_item in clicked_list:
                if d_item not in new_sel:
                    new_sel.append(d_item)
        st.session_state.popup_dests = new_sel
        st.session_state.popup_chart_rev += 1
        st.session_state.popup_ms_rev += 1
        _rerun_dialog("popup_trigger")

    # Multi-select Lokasi (tersinkronisasi dua arah dengan klik batang chart + mencakup lokasi di luar Top 10)
    chosen_ms = st.multiselect(
        "Filter Multi-Select Lokasi",
        options=all_color_dests,
        default=selected_dests,
        placeholder=f"Pilih 1 atau lebih {loc_upper} (kosongkan = semua {len(all_color_dests):,} lokasi warna {color_label})...",
        key=f"ms_popup_dest_{loc_slug}_{color_slug}_{st.session_state.popup_ms_rev}",
    )
    if list(chosen_ms) != selected_dests:
        st.session_state.popup_dests = list(chosen_ms)
        st.session_state.popup_chart_rev += 1
        _rerun_dialog("popup_trigger")

    # Bagian Interswitch (tersinkronisasi dengan selected_dests / ALL jika kosong)
    if st.session_state.popup_show_inter:
        st.divider()
        all_inter = (
            get_cached_interswitch(
                active_meta_info["id"],
                active_meta_info["name"],
                active_meta_info["modifiedTime"],
                _schema_v=SCHEMA_VERSION,
            )
            if active_meta_info is not None
            else run_interswitch_2tier(df_full_all)
        )

        if all_inter.empty:
            st.info(f"Tidak ditemukan rekomendasi transfer Depo-to-Depo untuk {scope_desc_lbl}.")
        else:
            target_skus = set(
                target_df["SKU_ID"].fillna("").astype(str).str.strip().str.upper().unique()
            )
            base_inter = filter_interswitch_df(
                all_inter,
                sel_kelompok=sel_kelompok,
                sku_query=sku_query,
                raw_full_df=df_full_all,
            )
            if not base_inter.empty and target_skus:
                sku_u_col = base_inter["SKU"].fillna("").astype(str).str.strip().str.upper()
                base_inter = base_inter[sku_u_col.isin(target_skus)].copy()
            else:
                base_inter = base_inter.iloc[0:0].copy()

            if active_color in ["Black", "Green"]:
                inter_base_dir = base_inter[base_inter["Depo Tujuan"].isin(target_dests)].copy()
            elif active_color in ["LightBrown", "Brown", "DarkGrey"]:
                inter_base_dir = base_inter[base_inter["Depo Pengirim"].isin(target_dests)].copy()
            else:
                inter_base_dir = base_inter[
                    base_inter["Depo Tujuan"].isin(target_dests)
                    | base_inter["Depo Pengirim"].isin(target_dests)
                ].copy()

            if inter_base_dir.empty:
                st.info(
                    f"Tidak ditemukan rekomendasi transfer Depo-to-Depo untuk **{scope_desc_lbl}** "
                    f"(catatan: simulasi Interswitch khusus rute `DEPO`-to-`DEPO` satuan `KRT`)."
                )
            else:
                ih1, ih2, ih3 = st.columns([2.5, 1.4, 1.25])
                with ih2:
                    tipe_pop_filter = st.selectbox(
                        "Filter Tipe Wilayah",
                        options=["Semua Tipe Wilayah", "Wilayah yang Sama", "Beda Wilayah (1 Provinsi)"],
                        label_visibility="collapsed",
                        key=f"sel_tipe_pop_inter_{loc_slug}_{color_slug}_{file_dest_tag}",
                    )
                inter_sub = filter_interswitch_df(inter_base_dir, tipe_wilayah=tipe_pop_filter)
                cnt_same = int((inter_sub["Tipe Wilayah"] == "Wilayah yang Sama").sum()) if not inter_sub.empty else 0
                cnt_prov = int((inter_sub["Tipe Wilayah"] == "Beda Wilayah (1 Provinsi)").sum()) if not inter_sub.empty else 0
                tot_krt = float(inter_sub["Suggest Interswitch"].sum()) if not inter_sub.empty else 0.0
                flt_sum = format_interswitch_filter_summary(
                    sel_kelompok=sel_kelompok,
                    sku_query=sku_query,
                    tipe_wilayah=tipe_pop_filter,
                )
                with ih1:
                    st.markdown(f"**Rekomendasi Interswitch — {scope_desc_lbl}**")
                    flt_cap = f" • {flt_sum}" if flt_sum else ""
                    st.caption(
                        f"**{len(inter_sub):,} rute ({tot_krt:,.0f} KRT)** • "
                        f"**{cnt_same:,}** Wilayah yang Sama • **{cnt_prov:,}** Beda Wilayah (1 Provinsi){flt_cap}"
                    )
                with ih3:
                    xl_sub = (
                        f"INTERSWITCH {scope_desc_lbl} ({color_label}) • Tanggal BPR: {bpr_date}"
                        + (f" • {flt_sum}" if flt_sum else "")
                    )
                    st.download_button(
                        "📥 Export Interswitch",
                        data=build_interswitch_excel(inter_sub, sub_title=xl_sub),
                        file_name=f"OT_Interswitch_{loc_slug}_{color_slug}_{file_dest_tag}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        disabled=inter_sub.empty,
                        key=f"dl_popup_inter_{loc_slug}_{color_slug}_{file_dest_tag}",
                    )
                if inter_sub.empty:
                    st.info("Tidak ada baris yang cocok dengan filter Tipe Wilayah tersebut.")
                else:
                    st.dataframe(
                        style_interswitch_df(inter_sub),
                        hide_index=True,
                        use_container_width=True,
                        height=300,
                    )

    # Bagian Tabel Detail + Stok LDC Source (selalu tampil: terfilter ke pilihan multi-select, atau semua warna tsb jika kosong)
    st.divider()
    MAX_PREVIEW_ROWS = 1000
    preview_df = target_df.head(MAX_PREVIEW_ROWS).copy()
    enriched_prev, src_codes_prev = enrich_with_ldc_source_stock(preview_df, df_full_all)

    src_badge = f" • LDC Source: **`{', '.join(src_codes_prev)}`**" if src_codes_prev else ""
    trunc_note = (
        f" • *(preview {MAX_PREVIEW_ROWS:,} baris pertama, klik **{dl_btn_lbl}** untuk semua {len(target_df):,} baris)*"
        if len(target_df) > MAX_PREVIEW_ROWS
        else ""
    )
    st.markdown(
        f"**Detail `{scope_desc_lbl}`** • **{len(target_df):,} baris** • Status **`{color_label}`**{src_badge}{trunc_note}"
    )

    disp_popup, _, avb_src_col, src_avb_colors = _format_enriched_detail_df(
        enriched_prev, src_codes_prev, is_disc=is_disc
    )
    color_cols_map = {"% Avb": enriched_prev["_color"]}
    if src_codes_prev and avb_src_col in disp_popup.columns:
        color_cols_map[avb_src_col] = src_avb_colors
    styled_popup = style_bp_badge_multi(disp_popup, color_cols_map)
    st.dataframe(styled_popup, hide_index=True, use_container_width=True, height=330)


# ==============================================================================
# POP-UP 2: DETAIL ITEM + INTERSWITCH SAAT KLIK GRAFIK AVAILABILITY (LDC / DEPO & AGEN)
# ==============================================================================
@st.dialog("Detail Item & Metrik Availability", width="large")
def open_avail_items_popup(
    df_scope: pd.DataFrame,
    df_full_all: pd.DataFrame,
    active_meta_info: dict | None,
    selected_dest: str,
    scope_title: str,
    loc_groups: list,
    mode: str,
    bpr_date: str,
    sel_kelompok: list | tuple = (),
    sku_query: str = "",
):
    mode_label = "Under Availability (< 100%)" if mode == "under" else "Over Availability (> 100%)"
    sub_df = df_scope[
        (~df_scope["_excluded"])
        & (df_scope["_loc_group"].isin(loc_groups))
        & (df_scope["Destination"].replace("", "(Blank)") == selected_dest)
    ].copy()

    if sub_df.empty:
        st.markdown(f"### `{selected_dest}` ({scope_title})")
        st.info("Tidak ditemukan item aktif untuk lokasi ini pada filter saat ini.")
        return

    tot_sku = int(sub_df["SKU_ID"].nunique())
    tot_norm = float(sub_df["Norm"].sum())
    tot_stock = float(sub_df["Stock"].sum())
    tot_git = float(sub_df["GIT Transfer"].sum())
    tot_avb = (tot_stock / tot_norm * 100.0) if tot_norm > 0 else 0.0
    avb_cls = get_avail_css_class(tot_stock, tot_norm)
    is_depo_loc = bool((sub_df["Location_Type"].astype(str).str.upper().str.strip() == "DEPO").any())
    show_inter_btn = (scope_title != "LDC") or is_depo_loc

    st.markdown(f"### `{selected_dest}` — {scope_title} (`{bpr_date}`)")
    st.caption(f"Dibuka dari grafik **{mode_label}** • Mengikuti filter global aktif.")

    m1, m2, m3, m4, m5 = st.columns(5)
    with m1:
        with st.container(border=True):
            st.markdown(f"<div class='kpi-sub-label'>Total SKU</div><div class='kpi-num-val'>{tot_sku:,}</div>", unsafe_allow_html=True)
    with m2:
        with st.container(border=True):
            st.markdown(f"<div class='kpi-sub-label'>Total Norm</div><div class='kpi-num-val'>{tot_norm:,.0f}</div>", unsafe_allow_html=True)
    with m3:
        with st.container(border=True):
            st.markdown(f"<div class='kpi-sub-label'>Total Stock</div><div class='kpi-num-val'>{tot_stock:,.0f}</div>", unsafe_allow_html=True)
    with m4:
        with st.container(border=True):
            st.markdown(f"<div class='kpi-sub-label'>Total GIT</div><div class='kpi-num-val'>{tot_git:,.0f}</div>", unsafe_allow_html=True)
    with m5:
        with st.container(border=True):
            st.markdown(f"<div class='kpi-sub-label'>% Availability</div><div class='kpi-avail-val {avb_cls}'>{tot_avb:.1f}%</div>", unsafe_allow_html=True)

    # Filter internal + tombol Interswitch + Export Excel
    if show_inter_btn:
        fc1, fc2, fc3, fc4 = st.columns([1.65, 1.55, 1.25, 1.1])
    else:
        fc1, fc2, fc4 = st.columns([1.8, 1.8, 1.25])
        fc3 = None

    with fc1:
        status_opt = st.selectbox(
            "Filter Status BPR",
            options=[
                "Semua Status",
                "Shortage (Black & Green)",
                "On Stock (Yellow, Red, Blue)",
                "Excess (Light Brown, Brown, Dark Grey)",
                "Undefined (Tosca)",
                "Discontinuing ([PO])",
            ],
            key=f"avb_pop_status_{selected_dest}_{mode}",
        )
    with fc2:
        sku_q_pop = st.text_input(
            "Cari SKU / Nama Item",
            placeholder="Ketik kode atau nama SKU...",
            key=f"avb_pop_sku_{selected_dest}_{mode}",
        )

    filt_df = sub_df.copy()
    status_map = {
        "Shortage (Black & Green)": ["Black", "Green"],
        "On Stock (Yellow, Red, Blue)": ["Yellow", "Red", "Blue"],
        "Excess (Light Brown, Brown, Dark Grey)": ["LightBrown", "Brown", "DarkGrey"],
        "Undefined (Tosca)": ["Tosca"],
        "Discontinuing ([PO])": ["Moss"],
    }
    if status_opt in status_map:
        filt_df = filt_df[filt_df["_color"].isin(status_map[status_opt])]
    if sku_q_pop.strip():
        q_txt = sku_q_pop.strip()
        m_id = filt_df["SKU_ID"].astype(str).str.contains(re.escape(q_txt), case=False, na=False)
        m_nm = filt_df["SKU_Desc"].astype(str).str.contains(re.escape(q_txt), case=False, na=False)
        filt_df = filt_df[m_id | m_nm]

    if not filt_df.empty:
        safe_n = filt_df["Norm"].where(filt_df["Norm"] > 0, np.nan)
        filt_df["_avb_num"] = (filt_df["Stock"] / safe_n) * 100.0
        filt_df["_gap_num"] = filt_df["Norm"] - filt_df["Stock"] - filt_df["GIT Transfer"]
        if mode == "under":
            filt_df = filt_df.sort_values(
                ["_avb_num", "_gap_num", "SKU_ID"],
                ascending=[True, False, True],
                na_position="last",
            )
        else:
            filt_df = filt_df.sort_values(
                ["_avb_num", "Stock", "SKU_ID"],
                ascending=[False, False, True],
                na_position="last",
            )

    dest_slug = re.sub(r"[^a-zA-Z0-9]+", "_", selected_dest).strip("_")

    if fc3 is not None:
        with fc3:
            st.markdown("<div style='height:1.65rem;'></div>", unsafe_allow_html=True)
            inter_lbl = "✖️ Tutup Interswitch" if st.session_state.avail_popup_show_inter else "⚡ Interswitch"
            if st.button(inter_lbl, use_container_width=True, key=f"btn_avb_pop_inter_{dest_slug}_{mode}"):
                st.session_state.avail_popup_show_inter = not st.session_state.avail_popup_show_inter
                _rerun_dialog("avail_popup_trigger")

    with fc4:
        st.markdown("<div style='height:1.65rem;'></div>", unsafe_allow_html=True)
        st.download_button(
            "📥 Export Excel",
            data=build_detail_with_ldc_source_excel(
                filt_df,
                df_full_all,
                title_label=f"Detail Item {selected_dest} ({mode_label})",
                bpr_date=bpr_date,
                include_ldc_matrix=True,
            ),
            file_name=f"OT_Items_{dest_slug}_{mode}_{bpr_date}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
            disabled=filt_df.empty,
            key=f"dl_avb_pop_{dest_slug}_{mode}",
        )

    # Panel Interswitch untuk Depo & Agen Under / Over Availability
    if show_inter_btn and st.session_state.avail_popup_show_inter:
        st.divider()
        if not is_depo_loc:
            loc_types_txt = ", ".join(sorted(sub_df["Location_Type"].astype(str).unique().tolist()))
            st.info(
                f"Simulasi Interswitch saat ini khusus rute **Depo-to-Depo** (`Location_Type = DEPO`). "
                f"Lokasi **`{selected_dest}`** bertipe **`{loc_types_txt}`** sehingga tidak memiliki rute Interswitch."
            )
        else:
            all_inter = (
                get_cached_interswitch(
                    active_meta_info["id"],
                    active_meta_info["name"],
                    active_meta_info["modifiedTime"],
                    _schema_v=SCHEMA_VERSION,
                )
                if active_meta_info is not None
                else run_interswitch_2tier(df_full_all)
            )

            dir_opts = (
                [
                    "Masuk ke Depo Ini (Penerima)",
                    "Keluar dari Depo Ini (Pengirim)",
                    "Semua (Masuk & Keluar)",
                ]
                if mode == "under"
                else [
                    "Keluar dari Depo Ini (Pengirim)",
                    "Masuk ke Depo Ini (Penerima)",
                    "Semua (Masuk & Keluar)",
                ]
            )
            ic1, ic2, ic3, ic4 = st.columns([2.15, 1.55, 1.35, 1.15])
            with ic2:
                dir_choice = st.selectbox(
                    "Arah Transfer",
                    options=dir_opts,
                    index=0,
                    label_visibility="collapsed",
                    key=f"sel_avb_inter_dir_{dest_slug}_{mode}",
                )
            with ic3:
                tipe_avb_filter = st.selectbox(
                    "Filter Tipe Wilayah",
                    options=["Semua Tipe Wilayah", "Wilayah yang Sama", "Beda Wilayah (1 Provinsi)"],
                    label_visibility="collapsed",
                    key=f"sel_avb_inter_tipe_{dest_slug}_{mode}",
                )

            inter_avb = filter_interswitch_df(
                all_inter,
                sel_kelompok=sel_kelompok,
                sku_query=sku_query,
                tipe_wilayah=tipe_avb_filter,
                raw_full_df=df_full_all,
            )
            if not inter_avb.empty and not filt_df.empty:
                target_skus_avb = set(
                    filt_df["SKU_ID"].fillna("").astype(str).str.strip().str.upper().unique()
                )
                inter_avb = inter_avb[
                    inter_avb["SKU"].fillna("").astype(str).str.strip().str.upper().isin(target_skus_avb)
                ].copy()
            elif not inter_avb.empty and filt_df.empty:
                inter_avb = inter_avb.iloc[0:0].copy()

            if not inter_avb.empty:
                if dir_choice.startswith("Masuk"):
                    inter_avb = inter_avb[inter_avb["Depo Tujuan"] == selected_dest].copy()
                elif dir_choice.startswith("Keluar"):
                    inter_avb = inter_avb[inter_avb["Depo Pengirim"] == selected_dest].copy()
                else:
                    inter_avb = inter_avb[
                        (inter_avb["Depo Tujuan"] == selected_dest)
                        | (inter_avb["Depo Pengirim"] == selected_dest)
                    ].copy()

            cnt_same = int((inter_avb["Tipe Wilayah"] == "Wilayah yang Sama").sum()) if not inter_avb.empty else 0
            cnt_prov = int((inter_avb["Tipe Wilayah"] == "Beda Wilayah (1 Provinsi)").sum()) if not inter_avb.empty else 0
            tot_krt = float(inter_avb["Suggest Interswitch"].sum()) if not inter_avb.empty else 0.0

            with ic1:
                st.markdown(f"**Rekomendasi Interswitch — `{selected_dest}`**")
                st.caption(
                    f"**{len(inter_avb):,} rute ({tot_krt:,.0f} KRT)** • "
                    f"**{cnt_same:,}** Wilayah yang Sama • **{cnt_prov:,}** Beda Wilayah (1 Provinsi)"
                )
            with ic4:
                xl_sub_avb = (
                    f"INTERSWITCH {selected_dest} ({mode_label}) • {dir_choice} • "
                    f"Tanggal BPR: {bpr_date}"
                )
                st.download_button(
                    "📥 Export",
                    data=build_interswitch_excel(inter_avb, sub_title=xl_sub_avb),
                    file_name=f"OT_Interswitch_{dest_slug}_{mode}_{bpr_date}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    disabled=inter_avb.empty,
                    key=f"dl_avb_inter_{dest_slug}_{mode}",
                )

            if inter_avb.empty:
                st.info(
                    f"Tidak ditemukan rekomendasi Interswitch untuk **`{selected_dest}`** "
                    f"pada arah **{dir_choice}** dan filter aktif."
                )
            else:
                st.dataframe(
                    style_interswitch_df(inter_avb),
                    hide_index=True,
                    use_container_width=True,
                    height=290,
                )
        st.divider()

    if filt_df.empty:
        st.warning("Tidak ada item yang cocok dengan filter status/pencarian di dalam pop-up.")
        return

    enriched_df, src_codes = enrich_with_ldc_source_stock(filt_df, df_full_all)
    disp_df, _, avb_src_col, src_avb_colors = _format_enriched_detail_df(enriched_df, src_codes)
    keep_cols = [
        "SKU", "SKU Name", "Group Item", "Norm (KRT)", "Stock (KRT)",
        "GIT Transfer (KRT)", "% Avb", "Source",
    ]
    if src_codes:
        for col in disp_df.columns:
            if col not in keep_cols and (col.startswith("Stock ") or col.startswith("% Avb ")):
                keep_cols.append(col)
    disp_show = disp_df[[c for c in keep_cols if c in disp_df.columns]]
    color_cols_map = {"% Avb": enriched_df["_color"]}
    if src_codes and avb_src_col in disp_show.columns:
        color_cols_map[avb_src_col] = src_avb_colors
    styled = style_bp_badge_multi(disp_show, color_cols_map)
    st.caption(f"Menampilkan **{len(disp_show):,} item** • Diurutkan dari % Avb {'terendah' if mode == 'under' else 'tertinggi'}.")
    st.dataframe(styled, hide_index=True, use_container_width=True, height=380)




# ==============================================================================
# POP-UP 3: PREVIEW SUGGEST INTERSWITCH 4 AREA (DEPO UMUM) — 100% SAMA DGN EXCEL
# ==============================================================================
@st.dialog("Preview Suggest Interswitch (DEPO UMUM - 4 Area)", width="large")
def open_batch_interswitch_preview_popup(
    active_meta_info: dict | None,
    raw_full_df: pd.DataFrame,
    bpr_date: str,
    sel_kelompok: list | tuple = (),
    sku_query: str = "",
):
    if active_meta_info is not None:
        inter_umum_all = get_cached_interswitch_depo_umum(
            active_meta_info["id"],
            active_meta_info["name"],
            active_meta_info["modifiedTime"],
            _schema_v=SCHEMA_VERSION,
        )
    else:
        full_tmp = ensure_bpr_schema(raw_full_df)
        inter_umum_all = run_interswitch_2tier(full_tmp[full_tmp["_loc_group"] == "DEPO UMUM"].copy())

    hc1, hc2, hc3 = st.columns([2.7, 1.45, 1.3])
    with hc2:
        tipe_batch_filter = st.selectbox(
            "Filter Tipe Wilayah",
            options=["Semua Tipe Wilayah", "Wilayah yang Sama", "Beda Wilayah (1 Provinsi)"],
            label_visibility="collapsed",
            key="sel_tipe_batch_preview",
        )

    inter_umum = filter_interswitch_df(
        inter_umum_all,
        sel_kelompok=sel_kelompok,
        sku_query=sku_query,
        tipe_wilayah=tipe_batch_filter,
    )
    flt_note = format_interswitch_filter_summary(
        sel_kelompok=sel_kelompok,
        sku_query=sku_query,
        tipe_wilayah=tipe_batch_filter,
    )

    with hc1:
        st.markdown(f"**Tanggal BPR: `{bpr_date}` • Lokasi: `DEPO UMUM`**")
        if flt_note:
            st.caption(f"Filter aktif (Preview & Excel): **{flt_note}**")
        else:
            st.caption("Menampilkan seluruh **Kelompok Item & SKU** pada 4 area DEPO UMUM.")

    with hc3:
        if active_meta_info is not None:
            xlsx_bytes = build_batch_interswitch_multisheet_excel(
                active_meta_info["id"],
                active_meta_info["name"],
                active_meta_info["modifiedTime"],
                bpr_date,
                sel_kelompok=tuple(sorted(sel_kelompok)) if sel_kelompok else (),
                sku_query=str(sku_query or "").strip(),
                tipe_wilayah=tipe_batch_filter,
                _schema_v=SCHEMA_VERSION,
            )
            has_flt = bool(sel_kelompok or str(sku_query or "").strip() or tipe_batch_filter != "Semua Tipe Wilayah")
            suf = "_Filtered" if has_flt else ""
            st.download_button(
                "📥 Download Excel",
                data=xlsx_bytes,
                file_name=f"OT_Suggest_Interswitch_DEPO_UMUM_{bpr_date}{suf}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
                key="dl_batch_inter_in_popup",
            )

    if not inter_umum.empty:
        wil_pengirim_norm = inter_umum["Wilayah Pengirim"].map(normalize_wilayah_key)
        wil_tujuan_norm = inter_umum["Wilayah Tujuan"].map(normalize_wilayah_key)
    else:
        wil_pengirim_norm = pd.Series(dtype=str)
        wil_tujuan_norm = pd.Series(dtype=str)

    tabs = st.tabs([cfg["sheet_name"] for cfg in BATCH_INTERSWITCH_SHEETS])
    for tab_obj, cfg in zip(tabs, BATCH_INTERSWITCH_SHEETS):
        with tab_obj:
            target_wil_set = {normalize_wilayah_key(w) for w in cfg["wilayah_list"]}
            if not inter_umum.empty:
                sub_area = inter_umum[
                    wil_pengirim_norm.isin(target_wil_set) | wil_tujuan_norm.isin(target_wil_set)
                ].copy()
            else:
                sub_area = pd.DataFrame()

            tot_rute = len(sub_area)
            tot_krt = float(sub_area["Suggest Interswitch"].sum()) if tot_rute > 0 else 0.0
            cnt_same = int((sub_area["Tipe Wilayah"] == "Wilayah yang Sama").sum()) if tot_rute > 0 else 0
            cnt_prov = int((sub_area["Tipe Wilayah"] == "Beda Wilayah (1 Provinsi)").sum()) if tot_rute > 0 else 0

            st.caption(
                f"Cakupan: **{cfg['desc']}** • **{tot_rute:,} rute ({tot_krt:,.0f} KRT)** • "
                f"**{cnt_same:,}** Wilayah yang Sama • **{cnt_prov:,}** Beda Wilayah (1 Provinsi)"
            )
            if sub_area.empty:
                st.info(f"Tidak ditemukan rekomendasi Interswitch DEPO UMUM untuk area **{cfg['sheet_name']}** dengan filter saat ini.")
            else:
                st.dataframe(
                    style_interswitch_df(sub_area),
                    hide_index=True,
                    use_container_width=True,
                    height=380,
                )


# ==============================================================================
# KOMPONEN EXECUTIVE SUMMARY (KPI, TREN, BPR COLOR, AVB BARS, TOP 10 TABLES)
# ==============================================================================
def render_compact_kpi_card(title: str, norm_val: float, stock_val: float, git_val: float):
    avail_pct = (stock_val / norm_val * 100.0) if norm_val > 0 else 0.0
    avail_cls = get_avail_css_class(stock_val, norm_val)
    with st.container(border=True):
        st.markdown(f"<div class='kpi-card-title'>{title}</div>", unsafe_allow_html=True)
        c1, c2, c3, c4 = st.columns([1.08, 1.08, 0.9, 0.94])
        with c1:
            st.markdown(f"<div class='kpi-sub-label'>Total Norm</div><div class='kpi-num-val'>{norm_val:,.0f}</div>", unsafe_allow_html=True)
        with c2:
            st.markdown(f"<div class='kpi-sub-label'>Total Stock</div><div class='kpi-num-val'>{stock_val:,.0f}</div>", unsafe_allow_html=True)
        with c3:
            st.markdown(f"<div class='kpi-sub-label'>GIT</div><div class='kpi-num-val'>{git_val:,.0f}</div>", unsafe_allow_html=True)
        with c4:
            st.markdown(f"<div class='kpi-sub-label'>Availability</div><div class='kpi-avail-val {avail_cls}'>{avail_pct:.1f}%</div>", unsafe_allow_html=True)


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
                        marker=dict(color=COLORS[c], line=dict(color="rgba(255,255,255,0.35)", width=0.8)),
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
                yaxis=dict(range=[0, 100], ticksuffix="%", showgrid=False, zeroline=False),
            )
            st.plotly_chart(fig_stack, use_container_width=True, key=f"trend_chart_stacked{key_suffix}")
            return

        if selected_metric == "Stock":
            y_vals, text_vals, line_color = trend_df["Stock"], [f"{v:,.0f}" for v in trend_df["Stock"]], "#0284C7"
            hover_tpl, y_tick_suffix, y_sep = "Tanggal: %{x}<br>Total Stock: %{y:,.0f} KRT<extra></extra>", "", True
        elif selected_metric == "Norm":
            y_vals, text_vals, line_color = trend_df["Norm"], [f"{v:,.0f}" for v in trend_df["Norm"]], "#D97706"
            hover_tpl, y_tick_suffix, y_sep = "Tanggal: %{x}<br>Total Norm: %{y:,.0f} KRT<extra></extra>", "", True
        else:
            y_vals, text_vals, line_color = trend_df["Availability"], [f"{v:.1f}%" for v in trend_df["Availability"]], "#16A34A"
            hover_tpl, y_tick_suffix, y_sep = "Tanggal: %{x}<br>Availability Stock: %{y:.1f}%<extra></extra>", "%", False

        max_y = float(y_vals.max()) if len(y_vals) > 0 else 0.0
        fig = go.Figure(
            data=[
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
            ]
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
        xaxis=dict(range=[0, max_cnt * 1.36 if max_cnt > 0 else 10], showgrid=False, zeroline=False),
        yaxis=dict(autorange="reversed", showgrid=False),
    )

    event = st.plotly_chart(
        fig,
        use_container_width=True,
        key=f"{chart_key}_{st.session_state.bar_chart_rev}",
        on_select="rerun",
        selection_mode="points",
    )
    if total > 0 and event and getattr(event, "selection", None) and event.selection.get("points"):
        pt0 = event.selection["points"][0]
        idx = pt0.get("point_index")
        if idx is None:
            idx = pt0.get("point_number")
        if idx is not None and 0 <= int(idx) < len(ORDER):
            st.session_state.popup_trigger = True
            st.session_state.avail_popup_trigger = False
            st.session_state.batch_inter_popup_trigger = False
            st.session_state.popup_color = ORDER[int(idx)]
            st.session_state.popup_scope_title = scope_title
            st.session_state.popup_loc_groups = loc_groups
            st.session_state.popup_dests = []
            st.session_state.popup_show_inter = False
            st.session_state.popup_chart_rev += 1
            st.session_state.popup_ms_rev += 1
            st.session_state.bar_chart_rev += 1
            trigger_app_rerun()


def render_top10_avail_bar_section(
    sub_df: pd.DataFrame,
    scope_title: str,
    loc_groups: list,
    mode: str,
    chart_key: str,
    chart_height: int = 320,
    right_margin: int = 74,
    show_picker: bool = True,
):
    """
    Grafik horizontal bar Top 10 Availability Stock (Total Stock / Total Norm * 100%)
    yang reusable untuk LDC maupun Depo & Agen + klik batang membuka pop-up detail item.
    """
    if not sub_df.empty:
        act_df = sub_df[~sub_df["_excluded"]].copy()
    else:
        act_df = pd.DataFrame()

    if act_df.empty:
        st.info(f"Tidak ada data {scope_title} pada filter saat ini.")
        return

    act_df["_dest_clean"] = act_df["Destination"].replace("", "(Blank)")
    agg = (
        act_df.groupby("_dest_clean", as_index=False)
        .agg(Norm=("Norm", "sum"), Stock=("Stock", "sum"), GIT=("GIT Transfer", "sum"))
        .rename(columns={"_dest_clean": "Destination"})
    )
    agg = agg[agg["Norm"] > 0].copy()

    if agg.empty:
        st.info(f"Tidak ada {scope_title} dengan Norm > 0 pada filter saat ini.")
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
        empty_msg = f"Tidak ada {scope_title} dengan Availability < 100% pada filter saat ini."
    else:
        cand = (
            agg[agg["Availability"] > 100.0]
            .sort_values(["Availability", "Diff", "Destination"], ascending=[False, False, True])
            .head(10)
            .reset_index(drop=True)
        )
        empty_msg = f"Tidak ada {scope_title} dengan Availability > 100% pada filter saat ini."

    if cand.empty:
        st.info(empty_msg)
        return

    bar_colors = [
        COLORS.get(bp_color_calc(float(r["Stock"]), float(r["Norm"])), "#0284C7")
        for _, r in cand.iterrows()
    ]
    bar_labels = [f"{v:.1f}%" for v in cand["Availability"]]
    custom_hover = list(zip(cand["Stock"], cand["Norm"], cand["GIT"], cand["Diff"]))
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
                    "Total GIT: %{customdata[2]:,.0f} KRT<br>"
                    "Selisih vs Norm: %{customdata[3]:+,.0f} KRT<br>"
                    "<i>Klik untuk detail item & Interswitch</i>"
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
        xaxis=dict(range=[0, x_upper], ticksuffix="%", showgrid=False, zeroline=False),
        yaxis=dict(autorange="reversed", showgrid=False),
    )

    event = st.plotly_chart(
        fig,
        use_container_width=True,
        key=f"{chart_key}_{st.session_state.avail_bar_rev}",
        on_select="rerun",
        selection_mode="points",
    )

    picked_list = _extract_plotly_selected_dests(event, cand["Destination"].tolist())
    chosen_dest = picked_list[0] if picked_list else None

    if show_picker and chosen_dest is None:
        picked = st.selectbox(
            f"Detail item {scope_title}",
            options=cand["Destination"].tolist(),
            index=None,
            placeholder=f"🔍 Atau pilih {scope_title} untuk buka pop-up detail item & Interswitch...",
            label_visibility="collapsed",
            key=f"pick_{chart_key}_{st.session_state.avail_bar_rev}",
        )
        if picked:
            chosen_dest = str(picked)

    if chosen_dest:
        st.session_state.avail_popup_trigger = True
        st.session_state.popup_trigger = False
        st.session_state.batch_inter_popup_trigger = False
        st.session_state.avail_popup_dest = chosen_dest
        st.session_state.avail_popup_scope = scope_title
        st.session_state.avail_popup_loc_groups = loc_groups
        st.session_state.avail_popup_mode = mode
        st.session_state.avail_popup_show_inter = False
        st.session_state.avail_bar_rev += 1
        trigger_app_rerun()


def render_top10_table(
    sub_df: pd.DataFrame,
    cats: list,
    mode: str,
    table_key: str,
    table_label: str,
    table_height: int | None = None,
):
    """Tabel Top 10 SKU Shortage / Excess dengan cross-filtering dua arah (global filter + klik baris)."""
    metric_col = "Qty Shortage (KRT)" if mode == "shortage" else "Qty Excess (KRT)"
    df_kwargs = {"hide_index": True, "use_container_width": True}
    if table_height is not None:
        df_kwargs["height"] = table_height

    if sub_df.empty:
        empty_disp = pd.DataFrame(columns=[
            "Kode Item", "SKU Name", "Location", "Norm", "Stock",
            "Physical BP", "GIT Transfer", metric_col,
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

    cand = cand[cand["_topQty"] > 0].sort_values("_topQty", ascending=False).head(10).reset_index(drop=True)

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

    event = None
    try:
        event = st.dataframe(
            styled,
            key=f"{table_key}_{st.session_state.top10_tbl_rev}",
            on_select="rerun",
            selection_mode="single-row",
            **df_kwargs,
        )
    except TypeError:
        st.dataframe(styled, **df_kwargs)

    st.caption(f"Top {len(disp)} baris • Peringkat berdasarkan {metric_col} • Klik baris untuk cross-filter SKU")

    if event is not None and getattr(event, "selection", None) and event.selection.get("rows"):
        row_idx = int(event.selection["rows"][0])
        if 0 <= row_idx < len(cand):
            clicked_sku = str(cand.iloc[row_idx]["SKU_ID"]).strip()
            clicked_dest = str(cand.iloc[row_idx]["Destination"]).strip()
            curr_q = str(st.session_state.get("search_sku", "") or "").strip()
            if clicked_sku and clicked_sku.upper() != curr_q.upper():
                st.session_state.pending_search_sku = clicked_sku
                st.session_state.top10_cf_origin = f"{table_label} • SKU <b>{clicked_sku}</b> ({clicked_dest})"
                st.session_state.top10_tbl_rev += 1
                st.session_state.ai_exec_state = None
                trigger_app_rerun()


def render_exec_summary_dashboard(
    scope_df: pd.DataFrame,
    raw_loaded_df: pd.DataFrame,
    drive_catalog: list,
    active_meta: dict | None,
    loc_list: list,
    wil_list: list,
    depo_list: list,
    kel_list: list,
    sku_q: str,
    key_suffix: str = "",
    slideshow_mode: bool = False,
    curr_slide_label: str = "ALL",
):
    lda_df = scope_df[scope_df["_loc_group"].isin(LDA_GROUPS)] if not scope_df.empty else create_empty_bpr_df()
    ldc_df = scope_df[scope_df["_loc_group"].isin(LDC_GROUPS)] if not scope_df.empty else create_empty_bpr_df()
    depo_kpi_df = scope_df[scope_df["_loc_group"].isin(DEPO_KPI_GROUPS)] if not scope_df.empty else create_empty_bpr_df()
    depo_agen_df = scope_df[scope_df["_loc_group"].isin(DEPO_AGEN_GROUPS)] if not scope_df.empty else create_empty_bpr_df()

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
            st.markdown(f"<div class='kpi-sub-label'>Total SKU</div><div class='kpi-num-val'>{uniq_sku:,}</div>", unsafe_allow_html=True)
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

    # Baris 1B: Gemini AI Executive Summary (Mode Normal saja)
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
                        all_inter_cached = (
                            get_cached_interswitch(
                                active_meta["id"],
                                active_meta["name"],
                                active_meta["modifiedTime"],
                                _schema_v=SCHEMA_VERSION,
                            )
                            if active_meta is not None
                            else run_interswitch_2tier(raw_loaded_df)
                        )
                        prompt_str = build_ai_executive_prompt(
                            bpr_date=st.session_state.selected_bpr_date or "-",
                            filter_summary=filter_desc,
                            trend_period=st.session_state.trend_period,
                            uniq_sku=uniq_sku,
                            norm_lda=norm_lda, stock_lda=stock_lda, git_lda=git_lda,
                            norm_l=norm_l, stock_l=stock_l, git_l=git_l,
                            norm_d=norm_d, stock_d=stock_d, git_d=git_d,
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
                        ai_text = generate_gemini_summary_cached(prompt_str, _schema_v=SCHEMA_VERSION)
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
                    safe_ai_md = curr_ai["text"].replace("->", "→").replace("<-", "←")
                    st.markdown(f"<div class='ai-insight-box'>\n\n{safe_ai_md}\n\n</div>", unsafe_allow_html=True)
                    st.caption(f"Dihasilkan oleh Gemini pada pukul {curr_ai['ts']} • Otomatis reset jika filter diubah.")

    # Baris 2: Trend BPR & BPR Color
    if slideshow_mode:
        c_tr, c_ldc, c_depo = st.columns([1.55, 1.0, 1.0])
        with c_tr:
            render_trend_section(trend_df, key_suffix=key_suffix, chart_height=230, compact_header=True)
        with c_ldc:
            with st.container(border=True):
                st.markdown("**BPR Color at LDC**")
                render_bpr_bar_section(ldc_df, "LDC", LDC_GROUPS, f"bar_ldc{key_suffix}", chart_height=230, right_margin=72)
        with c_depo:
            with st.container(border=True):
                st.markdown("**BPR Color at Depo & Agen**")
                render_bpr_bar_section(depo_agen_df, "Depo & Agen", DEPO_AGEN_GROUPS, f"bar_depo{key_suffix}", chart_height=230, right_margin=72)
    else:
        render_trend_section(trend_df, key_suffix=key_suffix)
        ch1, ch2 = st.columns(2)
        with ch1:
            with st.container(border=True):
                st.markdown("**BPR Color at LDC**")
                st.caption("Distribusi Physical BP Color (% | Jumlah Titik) untuk LDC & LDC PPI. Klik warna untuk Top 10 & download detail + Stok LDC Source.")
                render_bpr_bar_section(ldc_df, "LDC", LDC_GROUPS, f"bar_ldc{key_suffix}")
        with ch2:
            with st.container(border=True):
                st.markdown("**BPR Color at Depo & Agen**")
                st.caption("Distribusi Physical BP Color (% | Jumlah Titik) untuk DEPO Umum, DEPO SPM & AGEN Umum. Klik warna untuk Top 10 & download detail + Stok LDC Source.")
                render_bpr_bar_section(depo_agen_df, "Depo & Agen", DEPO_AGEN_GROUPS, f"bar_depo{key_suffix}")

    # Baris 3A: Top 10 LDC Under & Over Availability Stock (Tampil di Mode Normal, serta Slideshow saat ALL / LDC)
    show_ldc_avb = (not slideshow_mode) or (curr_slide_label in ["ALL", "LDC"])
    show_depo_avb = (not slideshow_mode) or (curr_slide_label != "LDC")

    if slideshow_mode:
        avb_h = 205 if (show_ldc_avb and show_depo_avb) else 285
        avb_rm = 66
    else:
        avb_h = 310
        avb_rm = 74

    if show_ldc_avb:
        lb1, lb2 = st.columns(2)
        with lb1:
            with st.container(border=True):
                st.markdown("**Top 10 LDC Under Availability**")
                if not slideshow_mode:
                    st.caption("Availability < 100% • Klik batang LDC untuk melihat daftar item (Stock, Norm, GIT, % Avb).")
                render_top10_avail_bar_section(
                    ldc_df, "LDC", LDC_GROUPS, "under",
                    f"bar_top10_ldc_under_avail{key_suffix}",
                    chart_height=avb_h, right_margin=avb_rm, show_picker=(not slideshow_mode),
                )
        with lb2:
            with st.container(border=True):
                st.markdown("**Top 10 LDC Over Availability**")
                if not slideshow_mode:
                    st.caption("Availability > 100% • Klik batang LDC untuk melihat daftar item (Stock, Norm, GIT, % Avb).")
                render_top10_avail_bar_section(
                    ldc_df, "LDC", LDC_GROUPS, "over",
                    f"bar_top10_ldc_over_avail{key_suffix}",
                    chart_height=avb_h, right_margin=avb_rm, show_picker=(not slideshow_mode),
                )

    if show_depo_avb:
        db1, db2 = st.columns(2)
        with db1:
            with st.container(border=True):
                st.markdown("**Top 10 Depo & Agen Under Availability**")
                if not slideshow_mode:
                    st.caption("Availability < 100% • Klik batang Depo/Agen untuk detail item & rekomendasi Interswitch.")
                render_top10_avail_bar_section(
                    depo_agen_df, "Depo & Agen", DEPO_AGEN_GROUPS, "under",
                    f"bar_top10_depo_under_avail{key_suffix}",
                    chart_height=avb_h, right_margin=avb_rm, show_picker=(not slideshow_mode),
                )
        with db2:
            with st.container(border=True):
                st.markdown("**Top 10 Depo & Agen Over Availability**")
                if not slideshow_mode:
                    st.caption("Availability > 100% • Klik batang Depo/Agen untuk detail item & rekomendasi Interswitch.")
                render_top10_avail_bar_section(
                    depo_agen_df, "Depo & Agen", DEPO_AGEN_GROUPS, "over",
                    f"bar_top10_depo_over_avail{key_suffix}",
                    chart_height=avb_h, right_margin=avb_rm, show_picker=(not slideshow_mode),
                )

    # Baris 4: Tabel Top 10 Item Shortage & Excess (HANYA di Mode Normal, cross-filtered + row-clickable!)
    if not slideshow_mode:
        t1, t2 = st.columns(2)
        with t1:
            with st.container(border=True):
                st.markdown("**Top 10 Shortage Stock at LDC**")
                st.caption("Black & Green • 10 SKU-Lokasi teratas berdasarkan gap terhadap Norm.")
                render_top10_table(ldc_df, ["Black", "Green"], "shortage", "tbl_top10_ldc_shortage", "Top 10 Shortage LDC")
        with t2:
            with st.container(border=True):
                st.markdown("**Top 10 Shortage Stock at Depo & Agen**")
                st.caption("Black & Green • 10 SKU-Lokasi teratas berdasarkan gap terhadap Norm.")
                render_top10_table(depo_agen_df, ["Black", "Green"], "shortage", "tbl_top10_depo_shortage", "Top 10 Shortage Depo & Agen")

        t3, t4 = st.columns(2)
        with t3:
            with st.container(border=True):
                st.markdown("**Top 10 Excess Stock at LDC**")
                st.caption("Light Brown, Brown & Dark Grey • 10 SKU-Lokasi teratas berdasarkan excess.")
                render_top10_table(ldc_df, ["LightBrown", "Brown", "DarkGrey"], "excess", "tbl_top10_ldc_excess", "Top 10 Excess LDC")
        with t4:
            with st.container(border=True):
                st.markdown("**Top 10 Excess Stock at Depo & Agen**")
                st.caption("Light Brown, Brown & Dark Grey • 10 SKU-Lokasi teratas berdasarkan excess.")
                render_top10_table(depo_agen_df, ["LightBrown", "Brown", "DarkGrey"], "excess", "tbl_top10_depo_excess", "Top 10 Excess Depo & Agen")


# ==============================================================================
# HALAMAN KHUSUS: UPLOAD DATA BPR
# ==============================================================================
def render_upload_view(drive_catalog: list, drive_error_msg: str | None):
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
                        st.session_state.upload_feedback = ("error", "Password otorisasi upload salah. Silakan coba lagi.")
        else:
            uh1, uh2 = st.columns([4.2, 1])
            with uh1:
                st.markdown("### 📤 Upload & Konversi File Excel BPR (.xlsx / .xls)")
                st.caption("Dilengkapi **Pagar Anti-Duplikat**: mendeteksi otomatis jika file yang sama sudah pernah di-upload atau memiliki tanggal BPR yang sama.")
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

                    existing_item = next((item for item in drive_catalog if item["bpr_date"] == cand_date), None)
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
                            bpr_date_str = extract_bpr_date_label(clean_xl_df, fallback_filename=uploaded_excel.name)
                            clean_xl_df["BPRDate"] = np.where(
                                clean_xl_df["BPRDate"].astype(str).str.strip() == "",
                                bpr_date_str,
                                clean_xl_df["BPRDate"],
                            )
                            content_sha = compute_bpr_content_fingerprint(clean_xl_df)
                            pq_name = f"BPR_ALL _{bpr_date_str}.parquet"
                            pq_bytes = convert_df_to_parquet_bytes(clean_xl_df)

                            save_status = upload_parquet_to_drive(folder_id, bpr_date_str, pq_name, pq_bytes, content_sha)
                            list_bpr_parquet_catalog.clear()
                            load_bpr_file_by_id.clear()
                            build_trend_df.clear()
                            get_cached_interswitch.clear()
                            get_cached_interswitch_depo_umum.clear()
                            build_batch_interswitch_multisheet_excel.clear()
                            build_detail_with_ldc_source_excel_cached.clear()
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
                            st.session_state.upload_feedback = ("error", f"Gagal upload & convert file Excel: {conv_err}")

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
# HALAMAN KHUSUS: DOWNLOAD EXCEL TREN BPR
# ==============================================================================
def render_trend_export_view(drive_catalog: list, available_dates: list, drive_error_msg: str | None):
    with st.container(border=True):
        st.markdown("**Filter Export Tren BPR Multi-Tanggal**")
        st.caption("Pilih rentang tanggal dan filter produk/lokasi, lalu klik **Submit & Export** untuk menarik data multi-tanggal dan menyiapkan file Excel.")

        if drive_error_msg is not None:
            st.warning(f"Koneksi Google Drive belum memuat file: {drive_error_msg}")
            return
        if not available_dates:
            st.info("Belum ada file Parquet BPR di Google Drive. Silakan upload melalui menu **Upload Data BPR**.")
            return

        asc_dates = sorted(available_dates)
        default_start_idx = max(0, len(asc_dates) - 7)

        r1_c1, r1_c2, r1_c3 = st.columns([1.1, 1.1, 1.8])
        with r1_c1:
            tr_start_date = st.selectbox("📅 Start Date", options=asc_dates, index=default_start_idx, key="tr_exp_start")
        with r1_c2:
            valid_end_dates = [d for d in asc_dates if d >= tr_start_date]
            tr_end_date = st.selectbox("📅 End Date", options=valid_end_dates, index=len(valid_end_dates) - 1, key="tr_exp_end")
        with r1_c3:
            tr_sku_search = st.text_input("🔍 Kode Item (SKU_ID)", placeholder="Cari SKU_ID (pisahkan koma jika >1)...", key="tr_exp_sku")

        ref_meta = next((x for x in drive_catalog if x["bpr_date"] == tr_end_date), drive_catalog[0])
        try:
            ref_df, _, _ = load_bpr_file_by_id(
                ref_meta["id"], ref_meta["name"], ref_meta["modifiedTime"], _schema_v=SCHEMA_VERSION
            )
            ref_df = ensure_bpr_schema(ref_df)
        except Exception:
            ref_df = create_empty_bpr_df()

        r2_c1, r2_c2, r2_c3, r2_c4 = st.columns(4)
        wil_opts_tr = sorted([w for w in ref_df["Wilayah"].unique() if str(w).strip() != ""]) if not ref_df.empty else []
        with r2_c1:
            tr_wilayah = st.multiselect("🗺️ Wilayah", options=wil_opts_tr, placeholder="Semua Wilayah", key="tr_exp_wil")
        sub_ref = ref_df[ref_df["Wilayah"].isin(tr_wilayah)] if (not ref_df.empty and tr_wilayah) else ref_df

        depo_opts_tr = sorted([d for d in sub_ref["Destination"].unique() if str(d).strip() != ""]) if not sub_ref.empty else []
        with r2_c2:
            tr_depo = st.multiselect("🏢 Depo", options=depo_opts_tr, placeholder="Semua Depo", key="tr_exp_depo")
        sub_ref = sub_ref[sub_ref["Destination"].isin(tr_depo)] if (not sub_ref.empty and tr_depo) else sub_ref

        kel_opts_tr = sorted([k for k in sub_ref["Kelompok Item"].unique() if str(k).strip() != ""]) if (not sub_ref.empty and "Kelompok Item" in sub_ref.columns) else []
        with r2_c3:
            tr_kelompok = st.multiselect("📦 Kelompok Item", options=kel_opts_tr, placeholder="Semua Kelompok Item", key="tr_exp_kel")
        sub_ref = sub_ref[sub_ref["Kelompok Item"].isin(tr_kelompok)] if (not sub_ref.empty and tr_kelompok) else sub_ref

        grp_opts_tr = sorted([g for g in sub_ref["Group Item"].unique() if str(g).strip() != ""]) if not sub_ref.empty else []
        with r2_c4:
            tr_group = st.multiselect("🏷️ Group Item", options=grp_opts_tr, placeholder="Semua Group Item", key="tr_exp_grp")

        seen_dates = set()
        selected_catalog = []
        for item in sorted(drive_catalog, key=lambda x: x["bpr_date"]):
            d_val = item["bpr_date"]
            if tr_start_date <= d_val <= tr_end_date and d_val not in seen_dates:
                seen_dates.add(d_val)
                selected_catalog.append(item)

        act_c1, act_c2 = st.columns([3.8, 1.3])
        with act_c1:
            st.caption(f"Rentang dipilih: **`{tr_start_date}`** s/d **`{tr_end_date}`** (**{len(selected_catalog)} hari**). Data baru akan ditarik setelah tombol **Submit & Export** diklik.")
        with act_c2:
            submit_clicked = st.button("🚀 Submit & Export", type="primary", use_container_width=True)

        if submit_clicked:
            with st.spinner(f"Menarik dan menyusun data tren {len(selected_catalog)} hari ({tr_start_date} s/d {tr_end_date})..."):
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

                export_trend_df = pd.concat(frames, ignore_index=True) if frames else create_empty_bpr_df()
                if export_trend_df.empty:
                    st.session_state.trend_export_payload = {"empty": True, "start_d": tr_start_date, "end_d": tr_end_date, "days": len(selected_catalog)}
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
                    st.session_state.trend_export_payload = {
                        "empty": False,
                        "start_d": tr_start_date,
                        "end_d": tr_end_date,
                        "days": len(selected_catalog),
                        "total_rows": len(export_trend_df),
                        "preview_df": disp_prev,
                        "preview_colors": preview_10["_color"].reset_index(drop=True),
                        "xlsx_bytes": build_trend_export_excel(export_trend_df),
                        "file_name": f"OT_Trend_BPR_{tr_start_date}_sd_{tr_end_date}.xlsx",
                    }

        payload = st.session_state.trend_export_payload
        if payload is None:
            st.info("Klik tombol **Submit & Export** di atas untuk menarik data tren dan menampilkan preview 10 baris.")
        elif payload.get("empty"):
            st.warning(f"Tidak ditemukan data yang cocok pada rentang `{payload['start_d']}` s/d `{payload['end_d']}` dengan kombinasi filter tersebut.")
        else:
            st.divider()
            p_info, p_btn = st.columns([3.8, 1.3])
            with p_info:
                st.success(f"Data siap diunduh! Total: **{payload['total_rows']:,} baris** dari **{payload['days']} hari** (`{payload['start_d']}` s/d `{payload['end_d']}`) • Menampilkan **Preview 10 Baris Pertama**:")
            with p_btn:
                st.download_button(
                    "📥 Download File Excel",
                    data=payload["xlsx_bytes"],
                    file_name=payload["file_name"],
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True,
                )
            st.dataframe(style_bp_badge(payload["preview_df"], "Physical BP", payload["preview_colors"]), hide_index=True, use_container_width=True)


# ==============================================================================
# HALAMAN KHUSUS: HOW TO USE
# ==============================================================================
def render_how_to_use_view():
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
                st.info("**1️⃣ Pilih Tanggal & Scope Area**\n\nBuka **Executive Summary**, pilih **Tanggal Analisis** (otomatis menampilkan tanggal BPR terbaru), lalu saring **Lokasi**, **Wilayah**, **Depo**, **Kelompok Item**, atau **Kode Item**.")
            with g2:
                st.info("**2️⃣ Baca KPI, Tren & Klik Grafik**\n\nKlik batang warna **BPR Color** untuk **Top 10 & Download Detail + Stok LDC Source**. Klik batang **LDC / Depo & Agen Availability** untuk pop-up item (`Stock`, `Norm`, `GIT`, `% Avb`).")
            with g3:
                st.info("**3️⃣ Cross-Filter Tabel & Interswitch**\n\nKlik baris pada **Tabel Top 10** untuk cross-filter SKU ke seluruh dashboard. Gunakan **📥 Suggest Interswitch** untuk unduh Excel Multi-Sheet 4 Area (**DEPO UMUM**).")

        with st.container(border=True):
            st.markdown("### Penjelasan Panel & Menu")
            st.markdown(
                """
- **Global Cross-Filter (Berlaku Lintas Menu):** Filter atas otomatis terbawa antar menu. Klik **Reset Filter** di kanan atas untuk kembali ke tampilan nasional.
- **Cross-Filter dari Tabel Top 10:** Klik baris pada salah satu dari 4 tabel *Top 10 Shortage/Excess* untuk langsung menyaring seluruh KPI, tren, grafik, dan tabel lain ke `SKU_ID` tersebut.
- **Top 10 LDC & Depo/Agen Under & Over Availability:** Menampilkan peringkat 10 lokasi LDC maupun Depo/Agen berdasarkan `Total Stock / Total Norm`. Klik batang lokasi untuk **pop-up daftar item** (`Stock`, `Norm`, `GIT`, `% Avb`), export Excel, dan **⚡ Interswitch** (khusus Depo).
- **Multi-Select Lokasi & Detail + Stok LDC Source di Pop-up BPR Color:** Klik satu atau beberapa batang lokasi (atau gunakan kotak *Multi-Select*). Jika lokasi dipilih, tombol **Detail + Stok LDC** dan **⚡ Interswitch** hanya memunculkan lokasi terpilih; jika kosong, memunculkan semua lokasi sesuai warna BPR yang diklik. Status Interswitch tampil dalam kolom terpisah **As Is** & **To Be** lengkap dengan warna BPR.
- **📥 Suggest Interswitch (Multi-Sheet DEPO UMUM) & 👀 Preview Interswitch:** 1-klik download maupun preview 4 sheet area (`Jabodetabek`, `Jabar`, `Jateng`, `Jatim`) + sheet `Panduan & Logic Suggest`, otomatis mengikuti filter multi-`Kelompok Item` dan multi-`SKU_ID`.
- **▶️ Auto-Slide (Mode TV):** Layar penuh otomatis memutar `ALL → LDC → DEPO UMUM → DEPO SPM → AGEN UMUM` setiap 20 detik (menampilkan KPI, Tren, BPR Color, dan grafik Under/Over Availability).
- **Download Excel Tren BPR & Upload Data BPR:** Export historis multi-tanggal via *Submit & Export*, serta upload admin ber-password dengan pagar anti-duplikat SHA-256.
                """
            )

    with tab_color:
        with st.container(border=True):
            st.markdown("### Standar Warna Physical BP (`Stock / Norm`)")
            st.caption("Baris dengan kondisi **Norm = 0 dan Stock = 0** otomatis dikecualikan agar tidak mendistorsi persentase.")
            color_defs = [
                ("Black", "≤ 1%", "Shortage Stock", "Stockout total / nyaris habis. Prioritas tertinggi pengisian stok (Interswitch / DO)."),
                ("Green", "> 1% – < 33%", "Shortage Stock", "Stok kritis (zona hijau BPR). Segera siapkan replenishment."),
                ("Yellow", "33% – < 66%", "On Stock", "Stok menengah, pantau pergerakan harian."),
                ("Red", "66% – 100%", "On Stock", "Stok sehat mendekati target Norm."),
                ("Blue", "> 100% – < 133%", "On Stock", "Stok optimal (batas aman minimum donor Interswitch)."),
                ("LightBrown", "133% – < 167%", "Excess Stock", "Mulai berlebih; kelebihan > 133% dapat didonorkan."),
                ("Brown", "167% – 200%", "Excess Stock", "Overstock tinggi. Tahan pengiriman baru."),
                ("DarkGrey", "> 200%", "Excess Stock", "Overstock ekstrem (>2x Norm)."),
                ("Tosca", "Norm = 0, Stock > 0", "Undefined Stock", "Ada fisik stok tapi Norm belum diset / 0."),
                ("Moss", "Label [PO] pada Nama SKU", "Discontinuing Stock", "Produk Phase-Out ([PO])."),
            ]
            rows_html = []
            for c_key, rng_txt, menu_grp, desc_txt in color_defs:
                badge = f"<span style='background:{COLORS[c_key]}; color:{FONTS[c_key]}; font-weight:700; padding:3px 10px; border-radius:6px; display:inline-block; min-width:105px; text-align:center;'>{LABEL.get(c_key, c_key)}</span>"
                rows_html.append(f"<tr><td>{badge}</td><td><b>{rng_txt}</b></td><td>{menu_grp}</td><td>{desc_txt}</td></tr>")
            st.markdown(
                f"<table class='guide-table'><thead><tr><th>Warna BPR</th><th>Range Physical BP</th><th>Kategori Menu</th><th>Arti Operasional</th></tr></thead><tbody>{''.join(rows_html)}</tbody></table>",
                unsafe_allow_html=True,
            )

        with st.container(border=True):
            st.markdown("### Rumus Metrik Utama")
            f1, f2 = st.columns(2)
            with f1:
                st.markdown("* **Availability Stock (%):** $$\\text{Availability} = \\frac{\\text{Total Stock}}{\\text{Total Norm}} \\times 100\\%$$\n* **Qty Shortage / Net Gap (KRT):** $$\\text{Qty Shortage} = \\max(0,\\; \\text{Norm} - \\text{Stock} - \\text{GIT Transfer})$$")
            with f2:
                st.markdown("* **Qty Excess (KRT):** $$\\text{Qty Excess} = \\max(0,\\; \\text{Stock} - \\text{Norm})$$\n* **Kuota Donor Interswitch:** $$\\text{Kuota Donor} = \\max(0,\\; \\text{Stock} - (133\\% \\times \\text{Norm}))$$")

    with tab_cases:
        cases = [
            ("Case 1: Cek Stok LDC Source Saat Agen Status Black/Green", "Klik batang <b>Black</b> pada grafik <b>BPR Color at Depo & Agen</b>, lalu klik <b>📥 Detail + Stok LDC</b>. Untuk Agen Sulsel (Source: <code>LDC005</code>), file Excel otomatis menampilkan kolom <b>Stock LDC005 (KRT)</b> sehingga langsung ketahuan apakah stok di LDC005 tersedia untuk segera kirim DO atau kosong dari pabrik."),
            ("Case 2: Drill-Down Item di Grafik Availability LDC", "Pada grafik <b>Top 10 LDC Under Availability</b>, klik batang <code>LDC001 Virtual Warehouse</code>. Pop-up langsung merinci seluruh item beserta <code>Norm</code>, <code>Stock</code>, <code>GIT Transfer</code>, dan <code>% Avb</code> yang diurutkan dari yang paling kritis."),
            ("Case 3: Cross-Filter SKU dari Tabel Top 10", "Klik salah satu baris SKU di tabel <b>Top 10 Shortage Stock at Depo & Agen</b>. Seluruh kartu KPI, grafik tren, grafik LDC, dan 4 tabel Top 10 otomatis terfilter ke SKU tersebut agar mudah dibandingkan antar titik."),
            ("Case 4: Kendalikan Overstock & Interswitch 2-Tier", "Gunakan tombol <b>📥 Suggest Interswitch</b> di header <i>Executive Summary</i> untuk menarik rekomendasi transfer <b>DEPO UMUM</b> per sheet area (Jabodetabek, Jabar, Jateng, Jatim) dengan batas aman donor 133% Norm."),
            ("Case 5: Audit Unknown Data & Laporan Tren Mingguan", "Cek kolom <b>Reason</b> di menu <i>Unknown Data</i> untuk membenahi master data, lalu tarik riwayat multi-tanggal di menu <i>Download Excel Tren BPR</i> via tombol <b>🚀 Submit & Export</b>."),
        ]
        for title_c, body_c in cases:
            with st.container(border=True):
                st.markdown(f"#### 📌 {title_c}")
                st.markdown(f"<div class='guide-case-box'>{body_c}</div>", unsafe_allow_html=True)
