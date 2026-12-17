"""Integrasi Gemini AI Executive Briefing (dinamis sesuai filter & shared cache)."""

MODULE_VERSION = "v24_sync_all_modules"

import numpy as np
import pandas as pd
import streamlit as st

from config import SCHEMA_VERSION, get_gemini_api_key
from data_service import match_sku_search

try:
    from google import genai
    HAS_GENAI_SDK = True
except ImportError:
    genai = None
    HAS_GENAI_SDK = False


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
        return "\n".join(
            f"  * [{r['SKU_ID']}] {r['SKU_Desc']} @ {r['Destination']} ({r['Wilayah']}): "
            f"Norm {r['Norm']:,.0f}, Stock {r['Stock']:,.0f} ({r['_bp_pct']}), "
            f"GIT {r['GIT Transfer']:,.0f}, {'Gap' if mode == 'shortage' else 'Excess'} {r['_q']:,.0f} KRT"
            for _, r in cand.iterrows()
        )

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
                for _, ir in inter_sub.sort_values("Suggest Interswitch", ascending=False).head(3).iterrows():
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

    return f"""Anda adalah Senior Supply Chain & Inventory Replenishment Analyst untuk Orang Tua (OT) Group.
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


@st.cache_data(ttl=3600, show_spinner=False)
def generate_gemini_summary_cached(prompt_text: str, _schema_v: str = SCHEMA_VERSION) -> str:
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
