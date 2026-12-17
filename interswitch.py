"""Engine simulasi Interswitch Depo-to-Depo 2-Tier, filter multi-kriteria & formatter tabel."""

MODULE_VERSION = "v24_sync_all_modules"

import pandas as pd
import streamlit as st

from config import COLORS, FONTS, LABEL, SCHEMA_VERSION
from data_service import (
    bp_color_calc,
    ensure_bpr_schema,
    load_bpr_file_by_id,
    match_sku_search,
    normalize_wilayah_key,
)


def run_interswitch_2tier(df_all: pd.DataFrame) -> pd.DataFrame:
    """
    Simulasi Interswitch Depo-to-Depo:
- Prioritas 1: Wilayah yang Sama
- Prioritas 2: Beda Wilayah (1 Provinsi / 1 Regional, misal 01-DKI <-> 02-BANTEN <-> 03-BODEBEK)
- Total Suggest Interswitch per pengirim dibatasi <= Excess (Stock - 133% Norm).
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

    for (_, provinsi, _), grp in depo.groupby(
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
                        "_sender_loc_group": d.get("_loc_group", ""),
                        "_receiver_loc_group": t.get("_loc_group", ""),
                        "Tipe Wilayah": tier_label,
                        "Provinsi": provinsi,
                        "SKU": d["SKU_ID"],
                        "SKU Name": d["SKU_Desc"],
                        "Kelompok Item": str(d.get("Kelompok Item", "") or "").strip(),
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

    return (
        pd.DataFrame(recs)
        .sort_values(
            ["_tier_order", "SKU", "Wilayah Tujuan", "Depo Tujuan"],
            ascending=[True, True, True, True],
        )
        .reset_index(drop=True)
    )


@st.cache_data(ttl=3600, max_entries=8, show_spinner=False)
def get_cached_interswitch(file_id: str, fname: str, mod_time: str, _schema_v: str = SCHEMA_VERSION) -> pd.DataFrame:
    """Shared cache Interswitch (seluruh DEPO) agar 50 user bersamaan tidak menghitung ulang."""
    full_df, _, _ = load_bpr_file_by_id(file_id, fname, mod_time, _schema_v=_schema_v)
    return run_interswitch_2tier(full_df)


@st.cache_data(ttl=3600, max_entries=8, show_spinner=False)
def get_cached_interswitch_depo_umum(
    file_id: str, fname: str, mod_time: str, _schema_v: str = SCHEMA_VERSION
) -> pd.DataFrame:
    """Shared cache Interswitch khusus DEPO UMUM (1 entry per tanggal BPR)."""
    full_df, _, _ = load_bpr_file_by_id(file_id, fname, mod_time, _schema_v=_schema_v)
    full_df = ensure_bpr_schema(full_df)
    depo_umum_df = full_df[full_df["_loc_group"] == "DEPO UMUM"].copy()
    return run_interswitch_2tier(depo_umum_df)


def filter_interswitch_df(
    inter_df: pd.DataFrame,
    sel_lokasi: list | tuple | None = None,
    sel_wilayah: list | tuple | None = None,
    sel_depo: list | tuple | None = None,
    sel_kelompok: list | tuple | None = None,
    sku_query: str = "",
    tipe_wilayah: str | None = None,
    raw_full_df: pd.DataFrame | None = None,
) -> pd.DataFrame:
    """
    Menyaring hasil Interswitch secara konsisten untuk PREVIEW maupun EXPORT EXCEL:
    - mendukung multi-select Lokasi, Wilayah, Depo, Kelompok Item (>1)
    - mendukung multi-SKU (dipisah koma / titik koma / enter)
    - mendukung filter Tipe Wilayah
    """
    if inter_df is None or inter_df.empty:
        return pd.DataFrame() if inter_df is None else inter_df.copy()

    sub = inter_df.copy()

    if sel_lokasi:
        loc_list = list(sel_lokasi)
        if "_sender_loc_group" in sub.columns and "_receiver_loc_group" in sub.columns:
            sub = sub[
                sub["_sender_loc_group"].isin(loc_list)
                | sub["_receiver_loc_group"].isin(loc_list)
            ]

    if sel_wilayah:
        wil_set = {str(w).strip() for w in sel_wilayah if str(w).strip()}
        if wil_set:
            sub = sub[
                sub["Wilayah Pengirim"].astype(str).str.strip().isin(wil_set)
                | sub["Wilayah Tujuan"].astype(str).str.strip().isin(wil_set)
            ]

    if sel_depo:
        depo_set = {str(d).strip() for d in sel_depo if str(d).strip()}
        if depo_set:
            sub = sub[
                sub["Depo Pengirim"].astype(str).str.strip().isin(depo_set)
                | sub["Depo Tujuan"].astype(str).str.strip().isin(depo_set)
            ]

    if sel_kelompok:
        kel_set = {str(k).strip().upper() for k in sel_kelompok if str(k).strip()}
        if kel_set:
            if "Kelompok Item" in sub.columns:
                sub = sub[sub["Kelompok Item"].fillna("").astype(str).str.strip().str.upper().isin(kel_set)]
            elif raw_full_df is not None and not raw_full_df.empty and "Kelompok Item" in raw_full_df.columns:
                valid_skus = set(
                    raw_full_df[
                        raw_full_df["Kelompok Item"].fillna("").astype(str).str.strip().str.upper().isin(kel_set)
                    ]["SKU_ID"].fillna("").astype(str).str.strip().str.upper().unique()
                )
                sub = sub[sub["SKU"].fillna("").astype(str).str.strip().str.upper().isin(valid_skus)]

    if str(sku_query or "").strip():
        sub = sub[match_sku_search(sub["SKU"], sku_query)]

    if tipe_wilayah and tipe_wilayah != "Semua Tipe Wilayah":
        sub = sub[sub["Tipe Wilayah"] == tipe_wilayah]

    return sub.reset_index(drop=True)


def format_interswitch_filter_summary(
    sel_kelompok: list | tuple | None = None,
    sku_query: str = "",
    sel_wilayah: list | tuple | None = None,
    sel_depo: list | tuple | None = None,
    tipe_wilayah: str | None = None,
) -> str:
    parts = []
    if sel_wilayah:
        parts.append(f"Wilayah: {', '.join(sel_wilayah)}")
    if sel_depo:
        parts.append(f"Depo: {', '.join(sel_depo)}")
    if sel_kelompok:
        parts.append(f"Kelompok Item: {', '.join(sel_kelompok)}")
    if str(sku_query or "").strip():
        parts.append(f"SKU: {str(sku_query).strip()}")
    if tipe_wilayah and tipe_wilayah != "Semua Tipe Wilayah":
        parts.append(f"Tipe: {tipe_wilayah}")
    return " | ".join(parts)


def _bp_status_label(val: str) -> str:
    s = str(val or "").strip()
    return LABEL.get(s, s)


def format_interswitch_display_df(idf: pd.DataFrame) -> pd.DataFrame:
    return pd.DataFrame({
        "Tipe Wilayah": idf["Tipe Wilayah"],
        "SKU": idf["SKU"],
        "SKU Name": idf["SKU Name"],
        "Kelompok Item": idf["Kelompok Item"] if "Kelompok Item" in idf.columns else "",
        "Wilayah Pengirim": idf["Wilayah Pengirim"],
        "Depo Pengirim": idf["Depo Pengirim"],
        "Norm Pengirim (KRT)": idf["Norm Pengirim"].map(lambda x: f"{x:,.0f}"),
        "Stock Pengirim (KRT)": idf["Stock Pengirim"].map(lambda x: f"{x:,.0f}"),
        "Status Pengirim (As Is)": idf["senderBefore"].map(_bp_status_label),
        "Status Pengirim (To Be)": idf["senderAfter"].map(_bp_status_label),
        "Wilayah Tujuan": idf["Wilayah Tujuan"],
        "Depo Tujuan": idf["Depo Tujuan"],
        "Status Tujuan (As Is)": idf["receiverBefore"].map(_bp_status_label),
        "Status Tujuan (To Be)": idf["receiverAfter"].map(_bp_status_label),
        "Suggest Interswitch (KRT)": idf["Suggest Interswitch"].map(lambda x: f"{x:,.0f}"),
        "Norm Tujuan (KRT)": idf["Norm Tujuan"].map(lambda x: f"{x:,.0f}"),
        "Stock Tujuan (KRT)": idf["Stock Tujuan"].map(lambda x: f"{x:,.0f}"),
        "GIT Transfer Tujuan (KRT)": idf["GIT Transfer Tujuan"].map(lambda x: f"{x:,.0f}"),
    })


def style_interswitch_df(idf: pd.DataFrame):
    """Mengembalikan Styler tabel preview Interswitch dengan warna exact BPR untuk As Is dan To Be."""
    if idf is None or idf.empty:
        return pd.DataFrame()
    idf_clean = idf.reset_index(drop=True)
    disp = format_interswitch_display_df(idf_clean)

    col_series_map = {
        "Status Pengirim (As Is)": idf_clean["senderBefore"],
        "Status Pengirim (To Be)": idf_clean["senderAfter"],
        "Status Tujuan (As Is)": idf_clean["receiverBefore"],
        "Status Tujuan (To Be)": idf_clean["receiverAfter"],
    }
    styler = disp.style
    for col_name, color_series in col_series_map.items():
        if col_name not in disp.columns:
            continue

        def _make_styles(s, cs=color_series):
            out = []
            for i in s.index:
                c = str(cs.loc[i] if i in cs.index else "").strip()
                if c in COLORS:
                    bg = COLORS[c]
                    fg = FONTS.get(c, "#FFFFFF")
                    border = " border: 1px solid #4B5563;" if c == "Black" else ""
                    out.append(f"background-color: {bg}; color: {fg}; font-weight: bold; text-align: center;{border}")
                else:
                    out.append("text-align: center;")
            return out

        styler = styler.apply(_make_styles, subset=[col_name])
    return styler
