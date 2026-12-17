"""Generator file Excel (.xlsx) ber-styling + Enrichment Stok LDC Source."""

MODULE_VERSION = "v24_sync_all_modules"

import io

import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import streamlit as st

from config import BATCH_INTERSWITCH_SHEETS, COLORS, FONTS, LABEL, SCHEMA_VERSION
from data_service import (
    bp_color_calc,
    build_ldc_stock_lookup,
    enrich_with_ldc_source_stock,
    ensure_bpr_schema,
    load_bpr_file_by_id,
    normalize_wilayah_key,
)
from interswitch import (
    filter_interswitch_df,
    format_interswitch_filter_summary,
    get_cached_interswitch_depo_umum,
)

EXCEL_BP_PALETTE = {
    "Black": ("000000", "FFFFFF"),
    "Green": ("00FF00", "000000"),
    "Yellow": ("FFFF00", "000000"),
    "Red": ("FF0000", "FFFFFF"),
    "Blue": ("0000FF", "FFFFFF"),
    "Light Brown": ("BF9000", "000000"),
    "LightBrown": ("BF9000", "000000"),
    "Brown": ("783F04", "FFFFFF"),
    "Dark Grey": ("666666", "FFFFFF"),
    "DarkGrey": ("666666", "FFFFFF"),
    "Tosca": ("6FDBE3", "000000"),
    "Hijau Lumut": ("254B12", "FFFFFF"),
    "Moss": ("254B12", "FFFFFF"),
}


def _prebuild_bp_styles():
    """Membuat cache objek PatternFill & Font sekali saja supaya penulisan Excel jauh lebih cepat."""
    return {
        k: (PatternFill("solid", fgColor=bg), Font(bold=True, color=fg))
        for k, (bg, fg) in EXCEL_BP_PALETTE.items()
    }


def style_bp_badge_multi(df_display: pd.DataFrame, col_color_map: dict):
    """Mewarnai satu atau lebih kolom badge % Avb sesuai kode warna BPR persis (aman terhadap index non-unik)."""
    if df_display.empty:
        return df_display

    disp_clean = df_display.reset_index(drop=True)
    styler = disp_clean.style
    for col_name, color_series in col_color_map.items():
        if col_name not in disp_clean.columns or color_series is None:
            continue
        cs_vals = list(color_series)

        def _make_styles(s, vals=cs_vals):
            styles = []
            for pos in range(len(s)):
                c = vals[pos] if pos < len(vals) else ""
                if c is None or (isinstance(c, float) and np.isnan(c)) or str(c).strip() == "":
                    styles.append("text-align: center;")
                else:
                    ck = str(c).strip()
                    bg = COLORS.get(ck, "#888888")
                    fg = FONTS.get(ck, "#FFFFFF")
                    border = " border: 1px solid #4B5563;" if ck == "Black" else ""
                    styles.append(f"background-color: {bg}; color: {fg}; font-weight: bold; text-align: center;{border}")
            return styles

        styler = styler.apply(_make_styles, subset=[col_name])
    return styler


def style_bp_badge(df_display: pd.DataFrame, col_name: str, color_series: pd.Series):
    return style_bp_badge_multi(df_display, {col_name: color_series})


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
        ws.auto_filter.ref = f"A1:L{max(1, ws.max_row)}"

        widths = [14, 42, 22, 24, 14, 14, 14, 18, 16, 18, 38, 22]
        for idx, w in enumerate(widths, start=1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = w

        header_fill = PatternFill("solid", fgColor="011834")
        header_font = Font(bold=True, color="FFFFFF")
        gold_border = Border(bottom=Side(style="medium", color="FCCD64"))
        center_align = Alignment(horizontal="center", vertical="center")
        bp_styles = _prebuild_bp_styles()

        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = gold_border

        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for c_idx in [5, 6, 9]:
                row[c_idx - 1].number_format = "#,##0"
            row[6].alignment = center_align
            color_val = str(row[7].value or "")
            if color_val in bp_styles:
                fill_obj, font_obj = bp_styles[color_val]
                for target_c in (row[6], row[7]):
                    target_c.fill = fill_obj
                    target_c.font = font_obj
                    target_c.alignment = center_align

    buf.seek(0)
    return buf.getvalue()


def build_detail_with_ldc_source_excel(
    df_sub: pd.DataFrame,
    raw_full_df: pd.DataFrame,
    title_label: str = "Detail BPR + Stok LDC Source",
    bpr_date: str = "-",
    include_ldc_matrix: bool = True,
) -> bytes:
    """
    Export Excel detail BPR yang otomatis menambahkan kolom STOK LDC SOURCE.
    - Jika seluruh baris hanya punya 1 LDC Source (misal Agen Sulsel -> LDC005),
      header kolom langsung dinamai 'Stock LDC005 (KRT)'.
    - Jika terdapat banyak LDC Source, tetap tampil kolom 'Kode LDC Source' & 'Stock LDC Source (KRT)'
      di Sheet 1 ('Detail'), ditambah Sheet 2 ('Per_LDC_Source') berisi kolom dinamis
      'Stock LDC001', 'Stock LDC002', 'Stock LDC005', dst.
    """
    enriched, unique_src_codes = enrich_with_ldc_source_stock(df_sub, raw_full_df)
    single_src_code = unique_src_codes[0] if len(unique_src_codes) == 1 else None

    stock_col_name = f"Stock {single_src_code} (KRT)" if single_src_code else "Stock LDC Source (KRT)"
    norm_col_name = f"Norm {single_src_code} (KRT)" if single_src_code else "Norm LDC Source (KRT)"
    avb_col_name = f"% Avb {single_src_code}" if single_src_code else "% Avb LDC Source"

    is_po_col = enriched["_color"] == "Moss" if not enriched.empty else pd.Series(dtype=bool)
    bp_disp = np.where(is_po_col, "[PO]", enriched["_bp_pct"]) if not enriched.empty else []

    out = pd.DataFrame({
        "SKU": enriched["SKU_ID"],
        "SKU Name": enriched["SKU_Desc"],
        "Kelompok Item": enriched["Kelompok Item"] if "Kelompok Item" in enriched.columns else "",
        "Group Item": enriched["Group Item"],
        "Unit": enriched["Unit"] if "Unit" in enriched.columns else "",
        "Norm (KRT)": enriched["Norm"],
        "Stock (KRT)": enriched["Stock"],
        "GIT Transfer (KRT)": enriched["GIT Transfer"],
        "% Avb (Physical BP)": bp_disp,
        "Physical BP Color": enriched["_color"].map(lambda c: "Hijau Lumut" if c == "Moss" else LABEL.get(c, c)),
        "Location Type": enriched["Location_Type"],
        "Wilayah": enriched["Wilayah"],
        "Destination": enriched["Destination"],
        "Source": enriched["Source"],
        "Kode LDC Source": enriched["_src_ldc_code"],
        stock_col_name: enriched["_src_ldc_stock"],
        norm_col_name: enriched["_src_ldc_norm"],
        avb_col_name: enriched["_src_ldc_avb"].map(lambda v: (v / 100.0) if pd.notna(v) else np.nan),
    })

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        out.to_excel(writer, sheet_name="Detail", startrow=2, index=False)
        ws = writer.sheets["Detail"]

        last_col = len(out.columns)
        last_col_ltr = openpyxl.utils.get_column_letter(last_col)
        ws.merge_cells(f"A1:{last_col_ltr}1")
        ws.merge_cells(f"A2:{last_col_ltr}2")

        navy_fill = PatternFill("solid", fgColor="011834")
        sub_fill = PatternFill("solid", fgColor="EAF0F6")
        src_hdr_fill = PatternFill("solid", fgColor="0F4C81")
        src_cell_fill = PatternFill("solid", fgColor="EFF6FF")
        gold_font = Font(bold=True, color="FCCD64", sz=10)
        white_bold = Font(bold=True, color="FFFFFF", sz=12)
        sub_font = Font(italic=True, color="1E293B", sz=10)
        center_align = Alignment(horizontal="center", vertical="center")
        wrap_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
        bp_styles = _prebuild_bp_styles()

        ws["A1"] = f"OT REPLENISHMENT SYSTEM - UPA | {title_label}"
        ws["A1"].fill = navy_fill
        ws["A1"].font = white_bold
        ws["A1"].alignment = Alignment(vertical="center")
        ws.row_dimensions[1].height = 24

        src_desc = (
            f"LDC Source terdeteksi: {', '.join(unique_src_codes)}"
            if unique_src_codes
            else "Tidak ada kode LDC pada kolom Source"
        )
        ws["A2"] = f"Tanggal BPR: {bpr_date} • Total: {len(out):,} baris • {src_desc}"
        ws["A2"].fill = sub_fill
        ws["A2"].font = sub_font
        ws["A2"].alignment = Alignment(vertical="center")
        ws.row_dimensions[2].height = 20

        ws.row_dimensions[3].height = 28
        for c_idx in range(1, last_col + 1):
            cell = ws.cell(row=3, column=c_idx)
            cell.fill = src_hdr_fill if c_idx >= 14 else navy_fill
            cell.font = gold_font if c_idx < 14 else Font(bold=True, color="FFFFFF", sz=10)
            cell.alignment = wrap_center

        widths = [13, 38, 20, 22, 8, 13, 13, 16, 15, 16, 14, 20, 32, 16, 15, 20, 19, 16]
        for idx, w in enumerate(widths, start=1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = w

        if ws.max_row >= 3:
            ws.auto_filter.ref = f"A3:{last_col_ltr}{ws.max_row}"
        ws.freeze_panes = "C4"

        for row in ws.iter_rows(min_row=4, max_row=ws.max_row):
            for c_idx in [6, 7, 8, 16, 17]:
                row[c_idx - 1].number_format = "#,##0"
            row[17].number_format = "0.0%"
            row[4].alignment = center_align
            row[8].alignment = center_align
            row[14].alignment = center_align
            row[17].alignment = center_align
            for c_idx in [15, 16, 17, 18]:
                row[c_idx - 1].fill = src_cell_fill

            color_val = str(row[9].value or "")
            if color_val in bp_styles:
                fill_obj, font_obj = bp_styles[color_val]
                for target_c in (row[8], row[9]):
                    target_c.fill = fill_obj
                    target_c.font = font_obj
                    target_c.alignment = center_align

            # Warna dinamis % Avb LDC Source sesuai rules BPR persis
            src_st_val = row[15].value
            src_nm_val = row[16].value
            if isinstance(src_st_val, (int, float)) and isinstance(src_nm_val, (int, float)) and (src_nm_val > 0 or src_st_val > 0):
                src_cat = bp_color_calc(float(src_st_val), float(src_nm_val))
                if src_cat in bp_styles:
                    s_fill, s_font = bp_styles[src_cat]
                    row[17].fill = s_fill
                    row[17].font = s_font
                    row[17].alignment = center_align

        # Sheet 2 opsional: Matrix per LDC jika >1 LDC source (memudahkan perbandingan lintas LDC per SKU)
        if include_ldc_matrix and len(unique_src_codes) > 1 and not enriched.empty:
            by_csu, _, by_cs_any, _, _ = build_ldc_stock_lookup(raw_full_df)
            matrix_base = enriched[
                ["SKU_ID", "SKU_Desc", "Kelompok Item", "Group Item", "Unit"]
            ].drop_duplicates().copy().sort_values(["SKU_ID", "Unit"]).reset_index(drop=True)

            # Batasi maksimal 20 kolom LDC agar sheet tetap nyaman dibaca
            ldc_cols = unique_src_codes[:20]
            for ldc_c in ldc_cols:
                vals = []
                for _, mr in matrix_base.iterrows():
                    sku_u = str(mr["SKU_ID"] or "").upper().strip()
                    unit_u = str(mr["Unit"] or "").upper().strip()
                    hit = by_csu.get((ldc_c, sku_u, unit_u)) or by_cs_any.get((ldc_c, sku_u))
                    vals.append(hit[0] if hit is not None else np.nan)
                matrix_base[f"Stock {ldc_c}"] = vals

            matrix_base = matrix_base.rename(columns={"SKU_ID": "SKU", "SKU_Desc": "SKU Name"})
            matrix_base.to_excel(writer, sheet_name="Matrix_Stok_LDC", index=False)
            ws_m = writer.sheets["Matrix_Stok_LDC"]
            ws_m.freeze_panes = "C2"
            ws_m.auto_filter.ref = f"A1:{openpyxl.utils.get_column_letter(len(matrix_base.columns))}{max(1, ws_m.max_row)}"

            m_widths = [14, 38, 20, 22, 8] + [15] * len(ldc_cols)
            for idx, w in enumerate(m_widths, start=1):
                ws_m.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = w

            for c_idx in range(1, len(matrix_base.columns) + 1):
                cell = ws_m.cell(row=1, column=c_idx)
                cell.fill = src_hdr_fill if c_idx > 5 else navy_fill
                cell.font = Font(bold=True, color="FFFFFF", sz=10)
                cell.alignment = wrap_center

            for row in ws_m.iter_rows(min_row=2, max_row=ws_m.max_row):
                for c_idx in range(6, len(matrix_base.columns) + 1):
                    row[c_idx - 1].number_format = "#,##0"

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
        ws.auto_filter.ref = f"A1:N{max(1, ws.max_row)}"

        widths = [14, 14, 40, 22, 24, 16, 22, 36, 10, 14, 14, 14, 18, 16]
        for idx, w in enumerate(widths, start=1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = w

        header_fill = PatternFill("solid", fgColor="011834")
        header_font = Font(bold=True, color="FCCD64")
        center_align = Alignment(horizontal="center", vertical="center")
        bp_styles = _prebuild_bp_styles()

        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for c_idx in [10, 11, 14]:
                row[c_idx - 1].number_format = "#,##0"
            row[11].alignment = center_align
            color_val = str(row[12].value or "")
            if color_val in bp_styles:
                fill_obj, font_obj = bp_styles[color_val]
                for target_c in (row[11], row[12]):
                    target_c.fill = fill_obj
                    target_c.font = font_obj
                    target_c.alignment = center_align

    buf.seek(0)
    return buf.getvalue()


def _populate_interswitch_worksheet(ws, sub_title: str, inter_df: pd.DataFrame, empty_msg: str):
    headers = [
        "Tipe Wilayah", "SKU", "SKU Name", "Kelompok Item", "Wilayah Pengirim", "Depo Pengirim",
        "Norm Pengirim (KRT)", "Stock Pengirim (KRT)", "GIT Transfer Pengirim (KRT)",
        "Status Pengirim (As Is)", "Status Pengirim (To Be)",
        "Wilayah Tujuan", "Depo Tujuan",
        "Status Tujuan (As Is)", "Status Tujuan (To Be)",
        "Suggest Interswitch (KRT)", "Norm Tujuan (KRT)", "Stock Tujuan (KRT)",
        "GIT Transfer Tujuan (KRT)",
    ]

    ws.append(["OT REPLENISHMENT SYSTEM - UPA"])
    ws.append([sub_title])
    ws.append(headers)

    last_col = len(headers)
    widths = [24, 14, 38, 22, 20, 34, 17, 17, 21, 19, 19, 20, 34, 19, 19, 23, 17, 17, 21]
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

    hdr_fill = PatternFill("solid", fgColor="011834")
    hdr_font = Font(bold=True, color="FCCD64", sz=10)
    wrap_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for cell in ws[3]:
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = wrap_center

    if inter_df.empty:
        ws.append([empty_msg])
        ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=last_col)
        ws["A4"].font = Font(italic=True, color="475569", sz=10)
        ws["A4"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[4].height = 24
        return

    for _, r in inter_df.iterrows():
        ws.append([
            r["Tipe Wilayah"], r["SKU"], r["SKU Name"], r.get("Kelompok Item", ""),
            r["Wilayah Pengirim"], r["Depo Pengirim"],
            r["Norm Pengirim"], r["Stock Pengirim"], r["GIT Transfer Pengirim"],
            LABEL.get(r["senderBefore"], r["senderBefore"]),
            LABEL.get(r["senderAfter"], r["senderAfter"]),
            r["Wilayah Tujuan"], r["Depo Tujuan"],
            LABEL.get(r["receiverBefore"], r["receiverBefore"]),
            LABEL.get(r["receiverAfter"], r["receiverAfter"]),
            r["Suggest Interswitch"], r["Norm Tujuan"], r["Stock Tujuan"],
            r["GIT Transfer Tujuan"],
        ])

    last_row = ws.max_row
    ws.auto_filter.ref = f"A3:{openpyxl.utils.get_column_letter(last_col)}{last_row}"
    ws.freeze_panes = "D4"

    same_fill = PatternFill("solid", fgColor="DCFCE7")
    same_font = Font(bold=True, color="166534")
    diff_fill = PatternFill("solid", fgColor="FEF3C7")
    diff_font = Font(bold=True, color="92400E")
    qty_fill = PatternFill("solid", fgColor="FFF5DF")
    qty_font = Font(bold=True, color="011834")
    default_fill = PatternFill("solid", fgColor="D9E1F2")
    default_font = Font(bold=True, color="24364D")
    center_align = Alignment(horizontal="center", vertical="center")
    status_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )
    bp_styles = _prebuild_bp_styles()

    for idx_row in range(4, last_row + 1):
        rec = inter_df.iloc[idx_row - 4]
        for c_num in [7, 8, 9, 16, 17, 18, 19]:
            ws.cell(row=idx_row, column=c_num).number_format = "#,##0"

        tipe_cell = ws.cell(row=idx_row, column=1)
        if rec["Tipe Wilayah"] == "Wilayah yang Sama":
            tipe_cell.fill = same_fill
            tipe_cell.font = same_font
        else:
            tipe_cell.fill = diff_fill
            tipe_cell.font = diff_font
        tipe_cell.alignment = center_align

        # Tampilkan warna exact BPR untuk AS IS dan TO BE (Pengirim & Tujuan)
        for col_idx, status_key in [
            (10, rec["senderBefore"]),
            (11, rec["senderAfter"]),
            (14, rec["receiverBefore"]),
            (15, rec["receiverAfter"]),
        ]:
            fill_obj, font_obj = bp_styles.get(status_key, (default_fill, default_font))
            cell = ws.cell(row=idx_row, column=col_idx)
            cell.fill = fill_obj
            cell.font = font_obj
            cell.alignment = center_align
            cell.border = status_border

        qty_cell = ws.cell(row=idx_row, column=16)
        qty_cell.fill = qty_fill
        qty_cell.font = qty_font


def build_interswitch_excel(inter_df: pd.DataFrame, sub_title: str | None = None) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Interswitch"
    hdr_sub = (
        sub_title
        or "INTERSWITCH RECOMMENDATION | Prioritas 1: Wilayah yang Sama • Prioritas 2: Beda Wilayah (1 Provinsi)"
    )
    _populate_interswitch_worksheet(
        ws,
        hdr_sub,
        inter_df,
        "Tidak ditemukan rekomendasi transfer Depo-to-Depo sesuai filter aktif.",
    )
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def _populate_interswitch_guide_sheet(ws, bpr_date: str, area_stats: list, filter_note: str = ""):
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
    flt_suffix = f" • Filter: {filter_note}" if filter_note else " • Filter Produk: Semua Kelompok Item & SKU"
    ws.append([f"Tanggal Analisis BPR: {bpr_date} • Filter Lokasi: Khusus DEPO UMUM • Satuan: Karton (KRT){flt_suffix}"])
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
    _add_rows([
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
            "Jika kebutuhan penerima belum tertutup dari wilayahnya sendiri, sistem mencarikan donor dari wilayah tetangga dalam satu grup regional (misal 01-DKI ↔ 02-BANTEN ↔ 03-BODEBEK).",
        ],
    ])
    ws.append([])

    _add_section_header(
        "3. CARA MEMBACA KOLOM DATA PADA TIAP SHEET AREA",
        ["Nama Kolom", "Format / Contoh Isi", "Cara Membaca & Tindakan Koor Wilayah"],
    )
    _add_rows([
        ["Tipe Wilayah", "Wilayah yang Sama / Beda Wilayah (1 Provinsi)", "Prioritaskan eksekusi 'Wilayah yang Sama' terlebih dahulu."],
        ["Depo Pengirim & Stock Pengirim", "DP BANDUNG | Stock Pengirim: 1,250 KRT", "Stok fisik awal sesuai BPR. Total kirim per pengirim tetap dibatasi agar sisa >= 133% Norm."],
        ["Status Pengirim (As Is / To Be)", "Dark Grey | Light Brown", "Dua kolom terpisah dengan warna BPR asli sebelum kirim (As Is) dan sesudah kirim (To Be)."],
        ["Depo Tujuan & Stock Tujuan", "DP GARUT | Stock Tujuan: 0 KRT", "Depo penerima yang sedang stockout (Black) atau kritis (Green)."],
        ["Status Tujuan (As Is / To Be)", "Black | Red", "Dua kolom terpisah dengan warna BPR asli sebelum terima (As Is) dan sesudah terima (To Be)."],
        ["Suggest Interswitch (KRT)", "240 KRT", "Jumlah karton yang direkomendasikan untuk ditransfer."],
        ["GIT Transfer Pengirim / Tujuan", "0 KRT / 150 KRT", "Barang dalam perjalanan saat data BPR ditarik."],
    ])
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
        ws.append([LABEL.get(c_key, c_key), rng_txt, meaning_txt])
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


@st.cache_data(ttl=3600, max_entries=16, show_spinner=False)
def build_batch_interswitch_multisheet_excel(
    file_id: str,
    fname: str,
    mod_time: str,
    bpr_date: str,
    sel_kelompok: tuple = (),
    sku_query: str = "",
    tipe_wilayah: str = "Semua Tipe Wilayah",
    _schema_v: str = SCHEMA_VERSION,
) -> bytes:
    inter_umum_all = get_cached_interswitch_depo_umum(
        file_id, fname, mod_time, _schema_v=_schema_v
    )
    inter_umum = filter_interswitch_df(
        inter_umum_all,
        sel_kelompok=sel_kelompok,
        sku_query=sku_query,
        tipe_wilayah=tipe_wilayah,
    )
    filter_note = format_interswitch_filter_summary(
        sel_kelompok=sel_kelompok,
        sku_query=sku_query,
        tipe_wilayah=tipe_wilayah,
    )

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
            sub_inter = inter_umum[
                wil_pengirim_norm.isin(target_wil_set) | wil_tujuan_norm.isin(target_wil_set)
            ].copy()
        else:
            sub_inter = pd.DataFrame()

        tot_rute = len(sub_inter)
        tot_krt = float(sub_inter["Suggest Interswitch"].sum()) if tot_rute > 0 else 0.0
        cnt_same = int((sub_inter["Tipe Wilayah"] == "Wilayah yang Sama").sum()) if tot_rute > 0 else 0
        cnt_prov = int((sub_inter["Tipe Wilayah"] == "Beda Wilayah (1 Provinsi)").sum()) if tot_rute > 0 else 0

        flt_part = f" • Filter: {filter_note}" if filter_note else ""
        sub_hdr = (
            f"AREA: {cfg['sheet_name'].upper()} ({cfg['desc']}) • Lokasi: DEPO UMUM • "
            f"Tanggal BPR: {bpr_date} • {tot_rute:,} Rute ({tot_krt:,.0f} KRT) • "
            f"{cnt_same:,} Wilayah Sama, {cnt_prov:,} Beda Wilayah (1 Provinsi){flt_part}"
        )
        _populate_interswitch_worksheet(
            ws,
            sub_hdr,
            sub_inter,
            f"Tidak ditemukan rekomendasi Interswitch DEPO UMUM untuk area {cfg['sheet_name']} ({cfg['desc']}) pada tanggal {bpr_date}{flt_part}.",
        )
        area_stats_for_guide.append([
            cfg["sheet_name"],
            cfg["desc"],
            f"{tot_rute:,} rute transfer ({tot_krt:,.0f} KRT) — {cnt_same:,} Wilayah yang Sama, {cnt_prov:,} Beda Wilayah (1 Provinsi)",
        ])

    ws_guide = wb.create_sheet(title="Panduan & Logic Suggest")
    _populate_interswitch_guide_sheet(ws_guide, bpr_date, area_stats_for_guide, filter_note=filter_note)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


@st.cache_data(ttl=3600, max_entries=16, show_spinner=False)
def build_detail_with_ldc_source_excel_cached(
    file_id: str,
    fname: str,
    mod_time: str,
    bpr_date: str,
    loc_groups: tuple,
    active_color: str,
    sel_dests: tuple,
    sel_lokasi: tuple = (),
    sel_wilayah: tuple = (),
    sel_depo: tuple = (),
    sel_kelompok: tuple = (),
    sku_query: str = "",
    title_label: str = "Detail BPR + Stok LDC Source",
    include_ldc_matrix: bool = True,
    _schema_v: str = SCHEMA_VERSION,
) -> bytes:
    """Wrapper ter-cache untuk download Detail + Stok LDC Source agar interaksi pop-up cepat & hemat RAM."""
    from data_service import apply_all_cross_filters

    full_df, _, _ = load_bpr_file_by_id(file_id, fname, mod_time, _schema_v=_schema_v)
    full_df = ensure_bpr_schema(full_df)
    eff_locs = [g for g in loc_groups if g in set(sel_lokasi)] if sel_lokasi else list(loc_groups)
    scoped = apply_all_cross_filters(
        full_df,
        eff_locs,
        list(sel_wilayah),
        list(sel_depo),
        list(sel_kelompok),
        sku_query,
    )
    sub = scoped[(~scoped["_excluded"]) & (scoped["_color"] == active_color)].copy()
    if sel_dests:
        sub = sub[sub["Destination"].replace("", "(Blank)").isin(set(sel_dests))].copy()
    return build_detail_with_ldc_source_excel(
        sub,
        full_df,
        title_label=title_label,
        bpr_date=bpr_date,
        include_ldc_matrix=include_ldc_matrix,
    )
