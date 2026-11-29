"""Dashboard Analisis Item Degrowth YoY — Toko TAMAN SURYA (Okt 2025 vs Okt 2026)."""

from __future__ import annotations

import hashlib
import io
from pathlib import Path

import pandas as pd
import streamlit as st

from utils.charts import (
    create_root_cause_breakdown_chart,
    create_root_cause_scatter_chart,
    create_top_losers_bar_chart,
    create_waterfall_chart,
    format_idr,
)
from utils.data_processor import (
    ROOT_CAUSE_ORDER,
    export_degrowth_to_excel,
    find_local_data_files,
    generate_mock_dataset,
    load_file,
    process_yoy_degrowth,
)

st.set_page_config(
    page_title="Analisis Item Degrowth YoY — Taman Surya",
    page_icon="📉",
    layout="wide",
    initial_sidebar_state="expanded",
)

pd.set_option("styler.render.max_elements", 2_000_000)

st.markdown(
    """
    <style>
        .block-container {
            padding-top: 1.4rem;
            padding-bottom: 2rem;
        }
        .kpi-card {
            background-color: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 10px;
            padding: 0.95rem 1.15rem;
            box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
            height: 100%;
        }
        .kpi-label {
            font-size: 0.8rem;
            font-weight: 600;
            color: #64748B;
            text-transform: uppercase;
            letter-spacing: 0.03em;
            margin-bottom: 0.3rem;
        }
        .kpi-value {
            font-size: 1.55rem;
            font-weight: 700;
            color: #0F172A;
            line-height: 1.2;
            margin-bottom: 0.3rem;
        }
        .kpi-sub {
            font-size: 0.82rem;
            font-weight: 500;
        }
        .delta-pos { color: #059669; }
        .delta-neg { color: #DC2626; }
        .delta-neu { color: #64748B; }
    </style>
    """,
    unsafe_allow_html=True,
)


@st.cache_data(show_spinner="Memuat dan memproses data lokal...")
def _load_local(path_2025: str, path_2026: str, mtime_25: float, mtime_26: float) -> pd.DataFrame:
    return process_yoy_degrowth(load_file(Path(path_2025)), load_file(Path(path_2026)))


def _drop_trailing_total_row(df: pd.DataFrame, filename: str) -> pd.DataFrame:
    """Drop empty trailing rows and the last Total row from uploaded Excel tables."""
    out = df.dropna(how="all").reset_index(drop=True)
    if filename.lower().endswith((".xlsx", ".xls")) and len(out) > 1:
        out = out.iloc[:-1].reset_index(drop=True)
    return out


@st.cache_data(show_spinner="Memproses 2 file yang diunggah...")
def _load_uploaded(b25: bytes, n25: str, b26: bytes, n26: str, digest: str) -> pd.DataFrame:
    f25, f26 = io.BytesIO(b25), io.BytesIO(b26)
    f25.name, f26.name = n25, n26
    df_25 = _drop_trailing_total_row(load_file(f25), n25)
    df_26 = _drop_trailing_total_row(load_file(f26), n26)
    return process_yoy_degrowth(df_25, df_26)


@st.cache_data(show_spinner="Menyiapkan data simulasi...")
def _load_mock() -> pd.DataFrame:
    df_25, df_26 = generate_mock_dataset(seed=42)
    return process_yoy_degrowth(df_25, df_26)


def _highlight_negative(val: object) -> str:
    if isinstance(val, (int, float)) and val < 0:
        return "color: #DC2626; font-weight: 600;"
    return ""


def _render_kpi_card(label: str, value: str, subtext: str, tone: str = "neu") -> None:
    tone_cls = {"pos": "delta-pos", "neg": "delta-neg", "neu": "delta-neu"}.get(tone, "delta-neu")
    st.markdown(
        f"""
        <div class="kpi-card">
            <div class="kpi-label">{label}</div>
            <div class="kpi-value">{value}</div>
            <div class="kpi-sub {tone_cls}">{subtext}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def main() -> None:
    local_2025, local_2026 = find_local_data_files(Path(__file__).resolve().parent)

    # --- Sidebar: Data Source ---
    with st.sidebar:
        st.header("📂 Sumber Data")
        uploaded_2025 = st.file_uploader(
            "File 1: Oktober 2025 (Baseline)",
            type=["xlsx", "csv"],
            key="upload_2025",
        )
        uploaded_2026 = st.file_uploader(
            "File 2: Oktober 2026 (Current)",
            type=["xlsx", "csv"],
            key="upload_2026",
        )

        both_uploaded = uploaded_2025 is not None and uploaded_2026 is not None
        one_uploaded = (uploaded_2025 is not None) ^ (uploaded_2026 is not None)

        use_mock = st.toggle(
            "Mode Simulasi (Mock Data)",
            value=False,
            disabled=both_uploaded,
            help="Nonaktif otomatis saat 2 file diunggah.",
        )

        if st.button("🔄 Muat Ulang Data", width="stretch"):
            st.cache_data.clear()
            st.rerun()

    # Uploaded files ALWAYS take priority when both are provided
    if both_uploaded:
        b25, b26 = uploaded_2025.getvalue(), uploaded_2026.getvalue()
        digest = hashlib.md5(b25 + b26).hexdigest()
        df_all = _load_uploaded(b25, uploaded_2025.name, b26, uploaded_2026.name, digest)
        source_label = f"Upload: {uploaded_2025.name} & {uploaded_2026.name}"
        source_key = f"up_{digest[:12]}"
        is_mock_active = False
    elif use_mock:
        df_all = _load_mock()
        source_label = "Mock Dataset (TAMAN SURYA)"
        source_key = "mock"
        is_mock_active = True
    elif local_2025 and local_2026:
        mtime_25 = local_2025.stat().st_mtime
        mtime_26 = local_2026.stat().st_mtime
        df_all = _load_local(str(local_2025), str(local_2026), mtime_25, mtime_26)
        source_label = f"Lokal: {local_2025.name} & {local_2026.name}"
        source_key = f"loc_{int(mtime_25)}_{int(mtime_26)}"
        is_mock_active = False
    else:
        df_all = _load_mock()
        source_label = "Mock Dataset (Fallback Otomatis)"
        source_key = "mock_fallback"
        is_mock_active = True

    if df_all is None or df_all.empty:
        st.error("Data kosong atau gagal dimuat.")
        st.stop()

    stores = sorted(df_all["Str nm"].unique().tolist())
    store_title = stores[0] if len(stores) == 1 else f"{len(stores)} Cabang"

    st.title(f"📉 Analisis Item Degrowth YoY — {store_title}")
    st.caption("Perbandingan Penjualan Ritel **Oktober 2025 (Baseline)** vs **Oktober 2026 (Current)**")

    if one_uploaded:
        missing_label = "File 2: Oktober 2026" if uploaded_2025 is not None else "File 1: Oktober 2025"
        st.warning(
            f"Anda baru mengunggah 1 file. Silakan unggah **{missing_label}** di sidebar agar dashboard menggunakan data upload Anda."
        )

    if is_mock_active:
        st.info("Saat ini dashboard sedang menampilkan **Mode Simulasi (Mock Data)**.")
    elif int(df_all["Is Degrowth"].sum()) == 0:
        st.info(
            f"Sumber aktif (`{source_label}`) memiliki angka penjualan yang sama antara Oktober 2025 dan Oktober 2026 (`0` item degrowth). "
            "Unggah file Oktober 2026 yang berbeda di sidebar atau aktifkan **Mode Simulasi (Mock Data)** untuk melihat simulasi grafik degrowth."
        )

    # --- Sidebar: Filters (keyed per data source so new uploads never retain stale selections) ---
    with st.sidebar:
        st.success(f"**Aktif:** {source_label}\n\nTotal baris: **{len(df_all):,}**")
        if both_uploaded and (
            uploaded_2025.name.lower().endswith((".xlsx", ".xls"))
            or uploaded_2026.name.lower().endswith((".xlsx", ".xls"))
        ):
            st.caption("ℹ️ Baris terakhir (Total) pada file Excel upload otomatis dihapus.")
        st.divider()
        st.header("🔍 Filter")

        if len(stores) > 1:
            sel_stores = st.multiselect(
                "Cabang Toko",
                options=stores,
                default=stores,
                key=f"stores_{source_key}",
            )
        else:
            sel_stores = stores

        cat_opts = sorted(df_all["cat-1 nm"].unique().tolist())
        sel_cats = st.multiselect(
            "Kategori (`cat-1 nm`)",
            options=cat_opts,
            placeholder="Semua Kategori",
            key=f"cats_{source_key}",
        )

        ven_opts = sorted(df_all["Ven nm"].unique().tolist())
        sel_vendors = st.multiselect(
            "Pemasok (`Ven nm`)",
            options=ven_opts,
            placeholder="Semua Pemasok",
            key=f"vendors_{source_key}",
        )

        trade_opts = sorted(df_all["Trade type"].unique().tolist())
        if len(trade_opts) > 1:
            sel_trades = st.multiselect(
                "Tipe Transaksi",
                options=trade_opts,
                default=trade_opts,
                key=f"trades_{source_key}",
            )
        else:
            sel_trades = trade_opts

        available_rc = [rc for rc in ROOT_CAUSE_ORDER if rc in set(df_all["Root-Cause Tag"])] or ROOT_CAUSE_ORDER
        sel_root_causes = st.multiselect(
            "Root-Cause Tag",
            options=available_rc,
            default=available_rc,
            key=f"rc_{source_key}",
        )

        degrowth_base = df_all[df_all["Is Degrowth"]]
        max_loss_abs = float(degrowth_base["Net Sale Diff"].abs().max()) if not degrowth_base.empty else 0.0
        if max_loss_abs > 0:
            step_val = max(1000.0, round(max_loss_abs / 100.0, -3))
            min_loss_nominal = st.slider(
                "Min. Kerugian Nominal (Rp)",
                min_value=0.0,
                max_value=max_loss_abs,
                value=0.0,
                step=min(step_val, max_loss_abs),
                format="Rp %,.0f",
                key=f"loss_{source_key}",
            )
        else:
            min_loss_nominal = 0.0

        max_growth_pct = st.slider(
            "Batas Net Sale Growth % (≤)",
            min_value=-100.0,
            max_value=0.0,
            value=0.0,
            step=5.0,
            format="%.0f%%",
            key=f"pct_{source_key}",
        )

    # Apply filters
    dim_mask = df_all["Str nm"].isin(sel_stores) & df_all["Trade type"].isin(sel_trades)
    if sel_cats:
        dim_mask &= df_all["cat-1 nm"].isin(sel_cats)
    if sel_vendors:
        dim_mask &= df_all["Ven nm"].isin(sel_vendors)

    df_dim = df_all[dim_mask].copy()

    deg_mask = (
        df_dim["Is Degrowth"]
        & df_dim["Root-Cause Tag"].isin(sel_root_causes)
        & (df_dim["Net Sale Diff"] <= -min_loss_nominal)
        & (df_dim["Net Sale Growth %"] <= max_growth_pct)
    )
    df_degrowth = df_dim[deg_mask].copy()

    # --- Row 1: 4 Executive KPI Cards ---
    net_2025 = float(df_dim["Net sale_2025"].sum())
    net_2026 = float(df_dim["Net sale_2026"].sum())
    net_delta_pct = ((net_2026 - net_2025) / net_2025 * 100.0) if net_2025 > 0 else 0.0

    active_skus = int(df_dim["Is Active"].sum())
    degrowth_skus = len(df_degrowth)
    degrowth_sku_pct = (degrowth_skus / active_skus * 100.0) if active_skus > 0 else 0.0

    lost_sales_value = float(df_degrowth["Net Sale Diff"].sum()) if not df_degrowth.empty else 0.0
    profit_impact = float(df_degrowth["Profit Diff"].sum()) if not df_degrowth.empty else 0.0

    k1, k2, k3, k4 = st.columns(4)
    with k1:
        tone = "pos" if net_delta_pct > 0 else ("neg" if net_delta_pct < 0 else "neu")
        arrow = "▲" if net_delta_pct > 0 else ("▼" if net_delta_pct < 0 else "•")
        _render_kpi_card(
            "Total Net Sale Okt 2026",
            format_idr(net_2026),
            f"{arrow} {net_delta_pct:+.2f}% vs Okt 2025 ({format_idr(net_2025)})",
            tone=tone,
        )
    with k2:
        _render_kpi_card(
            "SKU Mengalami Degrowth",
            f"{degrowth_skus:,} SKU",
            f"{degrowth_sku_pct:.1f}% dari {active_skus:,} SKU aktif",
            tone="neg" if degrowth_skus > 0 else "neu",
        )
    with k3:
        _render_kpi_card(
            "Total Lost Sales Value",
            format_idr(lost_sales_value),
            f"Akumulasi penurunan {degrowth_skus:,} SKU",
            tone="neg" if lost_sales_value < 0 else "neu",
        )
    with k4:
        p_tone = "neg" if profit_impact < 0 else ("pos" if profit_impact > 0 else "neu")
        _render_kpi_card(
            "Total Profit Impact",
            format_idr(profit_impact),
            "Selisih Profit amt item degrowth",
            tone=p_tone,
        )

    st.divider()

    # --- Row 2: Waterfall Kategori & Top 15 Item ---
    r2_left, r2_right = st.columns(2)
    with r2_left:
        st.plotly_chart(create_waterfall_chart(df_dim, top_n=10), width="stretch")
    with r2_right:
        st.plotly_chart(create_top_losers_bar_chart(df_degrowth, top_n=15), width="stretch")

    # --- Row 3: Scatter Quadrant & Donut Root-Cause ---
    r3_left, r3_right = st.columns(2)
    with r3_left:
        st.plotly_chart(create_root_cause_scatter_chart(df_degrowth), width="stretch")
    with r3_right:
        st.plotly_chart(create_root_cause_breakdown_chart(df_degrowth), width="stretch")

    st.divider()

    # --- Row 4: Detail Tabel SKU & Ekspor Excel ---
    st.subheader("📋 Detail SKU Mengalami Degrowth")
    ctrl_left, ctrl_right = st.columns([3, 1])
    with ctrl_left:
        search_query = st.text_input(
            "Cari SKU",
            placeholder="Ketik nama produk, kode produk, atau pemasok...",
            label_visibility="collapsed",
        ).strip()
    with ctrl_right:
        summary_metrics = {
            "net_sale_2025": net_2025,
            "net_sale_2026": net_2026,
            "net_sale_delta_pct": net_delta_pct,
            "active_skus": active_skus,
            "degrowth_skus": degrowth_skus,
            "degrowth_sku_pct": degrowth_sku_pct,
            "lost_sales_value": lost_sales_value,
            "profit_impact": profit_impact,
        }
        excel_bytes = export_degrowth_to_excel(df_degrowth, summary_metrics)
        st.download_button(
            label="📥 Download Excel (.xlsx)",
            data=excel_bytes,
            file_name="laporan_item_degrowth_taman_surya.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )

    table_df = df_degrowth
    if search_query:
        q_mask = (
            table_df["Prod cd"].str.contains(search_query, case=False, na=False)
            | table_df["Prod nm"].str.contains(search_query, case=False, na=False)
            | table_df["Ven nm"].str.contains(search_query, case=False, na=False)
        )
        table_df = table_df[q_mask]

    display_cols = [
        "Prod cd",
        "Prod nm",
        "Str nm",
        "cat-1 nm",
        "Net sale_2025",
        "Net sale_2026",
        "Net Sale Diff",
        "Net Sale Growth %",
        "Sale qty_2025",
        "Sale qty_2026",
        "Stk qty_2026",
        "Root-Cause Tag",
    ]
    table_view = (
        table_df[display_cols]
        .rename(
            columns={
                "Net sale_2025": "Net sale 2025",
                "Net sale_2026": "Net sale 2026",
                "Sale qty_2025": "Sale qty 2025",
                "Sale qty_2026": "Sale qty 2026",
                "Stk qty_2026": "Stk qty 2026",
            }
        )
        .sort_values("Net Sale Diff", ascending=True)
        .reset_index(drop=True)
    )

    st.caption(f"Menampilkan **{len(table_view):,}** SKU degrowth (diurutkan dari kerugian terbesar).")

    if table_view.empty:
        st.info("Tidak ada item degrowth untuk ditampilkan.")
    else:
        styled_df = table_view.style.map(
            _highlight_negative,
            subset=["Net Sale Diff", "Net Sale Growth %", "Stk qty 2026"],
        ).format(
            {
                "Net sale 2025": "{:,.0f}",
                "Net sale 2026": "{:,.0f}",
                "Net Sale Diff": "{:,.0f}",
                "Net Sale Growth %": "{:,.2f}%",
                "Sale qty 2025": "{:,.0f}",
                "Sale qty 2026": "{:,.0f}",
                "Stk qty 2026": "{:,.0f}",
            }
        )
        st.dataframe(styled_df, width="stretch", height=440)


if __name__ == "__main__":
    main()
