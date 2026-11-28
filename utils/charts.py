"""Plotly chart builders for the single-store YoY Item Degrowth Dashboard."""

from __future__ import annotations

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go

ROOT_CAUSE_COLORS: dict[str, str] = {
    "Discontinued / Zero Sale": "#DC2626",
    "Out of Stock / Supply Issue": "#EA580C",
    "Price Hike Impact": "#D97706",
    "Promo / Discount Reduction": "#7C3AED",
    "Organic Demand Drop": "#2563EB",
    "Growth / Stable": "#10B981",
}


def format_idr(value: float) -> str:
    """Format numeric value into compact Indonesian Rupiah string."""
    abs_val = abs(value)
    sign = "-" if value < 0 else ""
    if abs_val >= 1_000_000_000:
        return f"{sign}Rp {abs_val / 1_000_000_000:,.2f} M"
    if abs_val >= 1_000_000:
        return f"{sign}Rp {abs_val / 1_000_000:,.2f} Jt"
    return f"{sign}Rp {abs_val:,.0f}"


def _empty_figure(title: str, message: str) -> go.Figure:
    """Return a clean placeholder figure when filtered data is empty."""
    fig = go.Figure()
    fig.add_annotation(
        text=message,
        xref="paper",
        yref="paper",
        x=0.5,
        y=0.5,
        showarrow=False,
        font=dict(size=14, color="#64748B"),
    )
    fig.update_layout(
        title=dict(text=title, font=dict(size=15, color="#0F172A")),
        xaxis=dict(visible=False),
        yaxis=dict(visible=False),
        plot_bgcolor="white",
        paper_bgcolor="white",
        height=400,
        margin=dict(l=20, r=20, t=50, b=20),
    )
    return fig


def create_waterfall_chart(df_all: pd.DataFrame, top_n: int = 10) -> go.Figure:
    """Build Waterfall bridge of Net Sale Diff by category from Okt 2025 to Okt 2026."""
    title = "Kontribusi Perubahan Net Sale per Kategori (Okt 2025 → Okt 2026)"

    if df_all.empty:
        return _empty_figure(title, "Tidak ada data pada filter saat ini.")

    total_2025 = float(df_all["Net sale_2025"].sum())
    total_2026 = float(df_all["Net sale_2026"].sum())

    grouped = (
        df_all.groupby("cat-1 nm", as_index=False)["Net Sale Diff"]
        .sum()
        .assign(abs_diff=lambda d: d["Net Sale Diff"].abs())
        .sort_values("abs_diff", ascending=False)
    )

    if len(grouped) > top_n:
        top_df = grouped.head(top_n)[["cat-1 nm", "Net Sale Diff"]].copy()
        other_sum = float(grouped.iloc[top_n:]["Net Sale Diff"].sum())
        other_row = pd.DataFrame([{"cat-1 nm": "Lainnya", "Net Sale Diff": other_sum}])
        grouped = pd.concat([top_df, other_row], ignore_index=True)
    else:
        grouped = grouped[["cat-1 nm", "Net Sale Diff"]]

    grouped = grouped.sort_values("Net Sale Diff", ascending=True).reset_index(drop=True)

    x_labels = ["Okt 2025"] + grouped["cat-1 nm"].astype(str).tolist() + ["Okt 2026"]
    measures = ["absolute"] + ["relative"] * len(grouped) + ["total"]
    y_values = [total_2025] + grouped["Net Sale Diff"].tolist() + [total_2026]

    fig = go.Figure(
        go.Waterfall(
            orientation="v",
            measure=measures,
            x=x_labels,
            y=y_values,
            text=[format_idr(v) for v in y_values],
            textposition="outside",
            connector=dict(line=dict(color="#94A3B8", width=1, dash="dot")),
            increasing=dict(marker=dict(color="#10B981")),
            decreasing=dict(marker=dict(color="#EF4444")),
            totals=dict(marker=dict(color="#1E3A8A")),
            hovertemplate="<b>%{x}</b><br>Nilai: Rp %{y:,.0f}<extra></extra>",
        )
    )

    fig.update_layout(
        title=dict(text=title, font=dict(size=15, color="#0F172A")),
        yaxis=dict(title="Net Sale (Rp)", gridcolor="#F1F5F9", tickformat=",.0f"),
        xaxis=dict(tickangle=-28),
        plot_bgcolor="white",
        paper_bgcolor="white",
        showlegend=False,
        height=420,
        margin=dict(l=20, r=20, t=55, b=75),
    )
    return fig


def create_top_losers_bar_chart(df_degrowth: pd.DataFrame, top_n: int = 15) -> go.Figure:
    """Build Horizontal Bar Chart of Top N items with largest nominal Net Sale loss."""
    title = f"Top {top_n} Item dengan Kerugian Terbesar"

    if df_degrowth.empty:
        return _empty_figure(title, "Tidak ada item mengalami degrowth.")

    top_df = (
        df_degrowth.nsmallest(top_n, "Net Sale Diff")
        .sort_values("Net Sale Diff", ascending=False)
        .reset_index(drop=True)
    )
    top_df["Display Label"] = top_df["Prod nm"].str.slice(0, 36)

    colors = [ROOT_CAUSE_COLORS.get(tag, "#EF4444") for tag in top_df["Root-Cause Tag"]]
    customdata = np.stack(
        [
            top_df["Prod nm"],
            top_df["cat-1 nm"],
            top_df["Sale qty_2025"],
            top_df["Sale qty_2026"],
            top_df["Stk qty_2026"],
            top_df["Root-Cause Tag"],
            top_df["Net Sale Growth %"],
        ],
        axis=-1,
    )

    fig = go.Figure(
        go.Bar(
            x=top_df["Net Sale Diff"],
            y=top_df["Display Label"],
            orientation="h",
            marker=dict(color=colors),
            text=[format_idr(v) for v in top_df["Net Sale Diff"]],
            textposition="inside",
            insidetextanchor="start",
            customdata=customdata,
            hovertemplate=(
                "<b>%{customdata[0]}</b><br>"
                "Kategori: %{customdata[1]}<br>"
                "Net Sale Diff: <b>Rp %{x:,.0f}</b> (%{customdata[6]:.1f}%)<br>"
                "Qty 2025 → 2026: %{customdata[2]:,.0f} → %{customdata[3]:,.0f}<br>"
                "Stok Akhir 2026: %{customdata[4]:,.0f}<br>"
                "Root-Cause: <b>%{customdata[5]}</b>"
                "<extra></extra>"
            ),
        )
    )

    fig.update_layout(
        title=dict(text=title, font=dict(size=15, color="#0F172A")),
        xaxis=dict(title="Net Sale Diff (Rp)", gridcolor="#F1F5F9", tickformat=",.0f"),
        yaxis=dict(title="", automargin=True),
        plot_bgcolor="white",
        paper_bgcolor="white",
        height=420,
        margin=dict(l=10, r=20, t=55, b=40),
    )
    return fig


def create_root_cause_scatter_chart(df_degrowth: pd.DataFrame) -> go.Figure:
    """Build Scatter Plot Quadrant: Sale Qty Growth % vs Net Sale Growth %, sized by Stk qty 2026."""
    title = "Kuadran Diagnosis: Qty Growth % vs Net Sale Growth %"

    if df_degrowth.empty:
        return _empty_figure(title, "Tidak ada item mengalami degrowth.")

    plot_df = df_degrowth.copy()
    plot_df["Bubble Size"] = np.sqrt(plot_df["Stk qty_2026"].clip(lower=0) + 4.0)

    fig = px.scatter(
        plot_df,
        x="Sale Qty Growth %",
        y="Net Sale Growth %",
        size="Bubble Size",
        size_max=24,
        color="Root-Cause Tag",
        color_discrete_map=ROOT_CAUSE_COLORS,
        category_orders={"Root-Cause Tag": list(ROOT_CAUSE_COLORS.keys())},
        hover_name="Prod nm",
        custom_data=[
            "cat-1 nm",
            "Net Sale Diff",
            "Sale qty_2025",
            "Sale qty_2026",
            "Stk qty_2026",
            "Root-Cause Tag",
        ],
        render_mode="webgl" if len(plot_df) > 1500 else "auto",
    )

    fig.update_traces(
        marker=dict(opacity=0.75, line=dict(width=0.5, color="#FFFFFF")),
        hovertemplate=(
            "<b>%{hovertext}</b> (%{customdata[0]})<br>"
            "Qty Growth: %{x:.1f}% (%{customdata[2]:,.0f} → %{customdata[3]:,.0f})<br>"
            "Net Sale Growth: %{y:.1f}% (Diff: Rp %{customdata[1]:,.0f})<br>"
            "Stok Akhir 2026: %{customdata[4]:,.0f}<br>"
            "Root-Cause: <b>%{customdata[5]}</b>"
            "<extra></extra>"
        ),
    )

    fig.add_hline(y=0, line_dash="dash", line_color="#94A3B8", line_width=1)
    fig.add_vline(x=0, line_dash="dash", line_color="#94A3B8", line_width=1)

    fig.update_layout(
        title=dict(text=title, font=dict(size=15, color="#0F172A")),
        xaxis=dict(title="Sale Qty Growth (%)", gridcolor="#F1F5F9", zeroline=False),
        yaxis=dict(title="Net Sale Growth (%)", gridcolor="#F1F5F9", zeroline=False),
        legend=dict(
            title="",
            orientation="h",
            yanchor="bottom",
            y=-0.28,
            xanchor="center",
            x=0.5,
            font=dict(size=11),
        ),
        plot_bgcolor="white",
        paper_bgcolor="white",
        height=430,
        margin=dict(l=20, r=20, t=55, b=85),
    )
    return fig


def create_root_cause_breakdown_chart(df_degrowth: pd.DataFrame) -> go.Figure:
    """Build clean Donut Chart of Lost Sales Value and SKU count per Root-Cause Tag."""
    title = "Distribusi Lost Sales & Jumlah SKU per Root-Cause"

    if df_degrowth.empty:
        return _empty_figure(title, "Tidak ada item mengalami degrowth.")

    summary = (
        df_degrowth.groupby("Root-Cause Tag", as_index=False)
        .agg(
            SKU_Count=("Prod cd", "count"),
            Lost_Sales=("Net Sale Diff", lambda s: float(abs(s.sum()))),
        )
        .sort_values("Lost_Sales", ascending=False)
    )
    colors = [ROOT_CAUSE_COLORS.get(tag, "#64748B") for tag in summary["Root-Cause Tag"]]
    labels_with_sku = [
        f"{row['Root-Cause Tag']} ({int(row['SKU_Count']):,} SKU)"
        for _, row in summary.iterrows()
    ]
    total_lost = float(summary["Lost_Sales"].sum())

    fig = go.Figure(
        go.Pie(
            labels=labels_with_sku,
            values=summary["Lost_Sales"],
            hole=0.56,
            marker=dict(colors=colors, line=dict(color="#FFFFFF", width=2)),
            textinfo="percent",
            textposition="inside",
            customdata=summary["SKU_Count"],
            hovertemplate=(
                "<b>%{label}</b><br>"
                "Lost Sales: Rp %{value:,.0f} (%{percent})<br>"
                "Jumlah SKU: %{customdata:,}"
                "<extra></extra>"
            ),
        )
    )

    fig.add_annotation(
        text=f"<b>{format_idr(total_lost)}</b><br><span style='font-size:11px;color:#64748B'>{int(summary['SKU_Count'].sum()):,} SKU</span>",
        x=0.5,
        y=0.5,
        showarrow=False,
        font=dict(size=14, color="#0F172A"),
    )

    fig.update_layout(
        title=dict(text=title, font=dict(size=15, color="#0F172A")),
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=-0.26,
            xanchor="center",
            x=0.5,
            font=dict(size=11),
        ),
        plot_bgcolor="white",
        paper_bgcolor="white",
        height=430,
        margin=dict(l=15, r=15, t=55, b=85),
    )
    return fig
