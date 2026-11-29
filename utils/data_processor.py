"""Data loading, cleaning, YoY degrowth calculation, root-cause tagging, and Excel export."""

from __future__ import annotations

import io
import re
from pathlib import Path
from typing import Any

import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

KEY_COLS: list[str] = [
    "Store",
    "Str nm",
    "cat-1",
    "cat-1 nm",
    "Prod cd",
    "Prod nm",
    "Vendor",
    "Ven nm",
    "Trade type",
]

OPTIONAL_ID_COLS: list[str] = [
    "Barcode",
    "Spec",
]

SUM_NUMERIC_COLS: list[str] = [
    "Sale qty",
    "Tot sale amt",
    "Sale d/c",
    "Sale vat",
    "Net sale",
    "Sale cost",
    "Profit amt",
    "Adj Profit amt",
    "Begin qty",
    "Pur qty",
    "Pur qty2",
    "Stk qty",
    "Stk-adj qty",
    "Stri Qty",
    "Stro Qty",
]

RATE_NUMERIC_COLS: list[str] = [
    "NetSaleAmt/SaleQty",
    "Profit rt",
    "Adj Profit rt",
]

ALL_NUMERIC_COLS: list[str] = SUM_NUMERIC_COLS + RATE_NUMERIC_COLS

ROOT_CAUSE_ORDER: list[str] = [
    "Discontinued / Zero Sale",
    "Out of Stock / Supply Issue",
    "Price Hike Impact",
    "Promo / Discount Reduction",
    "Organic Demand Drop",
]

GROWTH_TAG = "Growth / Stable"


def clean_column_names(df: pd.DataFrame) -> pd.DataFrame:
    """Strip excess whitespace and ERP sort indicators (e.g. '▲', '▼') from column names."""
    cleaned_cols: list[str] = []
    for col in df.columns:
        name = str(col)
        name = re.sub(r"[▲▼△▽]", "", name)
        name = re.sub(r"\s+", " ", name).strip()
        cleaned_cols.append(name)

    out = df.copy()
    out.columns = cleaned_cols

    # Map common case/spacing/underscore variations to canonical ERP column names
    canonical = KEY_COLS + OPTIONAL_ID_COLS + ALL_NUMERIC_COLS
    canonical_lookup = {re.sub(r"[\s_]+", "", c.lower()): c for c in canonical}
    rename_map: dict[str, str] = {}
    for col in out.columns:
        key = re.sub(r"[\s_]+", "", col.lower())
        if key in canonical_lookup and col != canonical_lookup[key]:
            rename_map[col] = canonical_lookup[key]
    if rename_map:
        out = out.rename(columns=rename_map)

    return out


def parse_numeric_series(series: pd.Series) -> pd.Series:
    """Convert a Series to numeric float, handling thousand separators, parentheses, and NaNs."""
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce").fillna(0.0).astype(float)

    s = series.astype(str).str.strip()
    s = s.replace({"": "0", "nan": "0", "None": "0", "NULL": "0", "-": "0"})
    # Convert accounting negative format (1,234) -> -1234
    s = s.str.replace(r"^\((.+)\)$", r"-\1", regex=True)
    # Remove currency symbols and spaces
    s = s.str.replace(r"[RpIDR\s]", "", regex=True)
    # Remove comma thousand separators when used with 3-digit groups or multiple commas
    s = s.str.replace(",", "", regex=False)
    return pd.to_numeric(s, errors="coerce").fillna(0.0).astype(float)


def _clean_code_series(series: pd.Series) -> pd.Series:
    """Standardize ID/code columns as clean strings without trailing '.0'."""
    s = series.fillna("").astype(str).str.strip()
    s = s.replace({"nan": "", "None": "", "<NA>": ""})
    s = s.str.replace(r"\.0+$", "", regex=True)
    return s


def clean_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Clean column names, enforce string types on IDs, and enforce numeric types on metrics."""
    out = clean_column_names(df)

    for col in KEY_COLS + OPTIONAL_ID_COLS:
        if col not in out.columns:
            out[col] = ""

    code_cols = {"Store", "cat-1", "Prod cd", "Barcode", "Vendor"}
    for col in KEY_COLS + OPTIONAL_ID_COLS:
        if col == "Prod nm":
            # Preserve original Prod nm values without stripping or modifying text
            if out[col].isna().any():
                out[col] = out[col].fillna("")
            continue
        if col in code_cols:
            out[col] = _clean_code_series(out[col])
        else:
            s = out[col].fillna("").astype(str).str.strip()
            s = s.replace({"nan": "", "None": "", "<NA>": ""})
            out[col] = s

    # Provide readable fallback label for empty categorical display columns
    for cat_col in ("Str nm", "cat-1 nm", "Ven nm", "Trade type"):
        out[cat_col] = out[cat_col].replace("", "Unknown")

    for col in ALL_NUMERIC_COLS:
        if col not in out.columns:
            out[col] = 0.0
        else:
            out[col] = parse_numeric_series(out[col])

    return out


def load_file(file_source: Any, drop_last_row: bool = False) -> pd.DataFrame:
    """Load an Excel (.xlsx/.xls) or CSV (.csv) file from a path or Streamlit UploadedFile."""
    if isinstance(file_source, (str, Path)):
        path = Path(file_source)
        suffix = path.suffix.lower()
        if suffix == ".csv":
            df = _read_csv_flexible(path)
            is_excel = False
        else:
            df = pd.read_excel(path, engine="openpyxl")
            is_excel = True
    else:
        # Streamlit UploadedFile / BytesIO
        if hasattr(file_source, "seek"):
            file_source.seek(0)
        filename = getattr(file_source, "name", "").lower()
        if filename.endswith(".csv"):
            df = _read_csv_flexible(file_source)
            is_excel = False
        else:
            df = pd.read_excel(file_source, engine="openpyxl")
            is_excel = True

    df = df.dropna(how="all").reset_index(drop=True)
    if drop_last_row and is_excel and len(df) > 1:
        # Remove the trailing summary/total row from uploaded Excel tables
        df = df.iloc[:-1].reset_index(drop=True)
    return df


def _read_csv_flexible(source: Any) -> pd.DataFrame:
    """Read CSV supporting comma or semicolon delimiters."""
    if hasattr(source, "seek"):
        source.seek(0)
    try:
        df = pd.read_csv(source, sep=None, engine="python")
    except Exception:
        if hasattr(source, "seek"):
            source.seek(0)
        df = pd.read_csv(source)
    return df


def find_local_data_files(base_dir: Path | None = None) -> tuple[Path | None, Path | None]:
    """Search root folder and data/ folder for Okt 2025 and Okt 2026 baseline/current files."""
    root = base_dir or Path.cwd()
    candidates_2025 = [
        root / "okt 2025.xlsx",
        root / "okt_2025.xlsx",
        root / "data" / "okt_2025.xlsx",
        root / "data" / "okt 2025.xlsx",
        root / "okt 2025.csv",
        root / "okt_2025.csv",
        root / "data" / "okt_2025.csv",
        root / "data" / "okt 2025.csv",
    ]
    candidates_2026 = [
        root / "okt 2026.xlsx",
        root / "okt_2026.xlsx",
        root / "data" / "okt_2026.xlsx",
        root / "data" / "okt 2026.xlsx",
        root / "okt 2026.csv",
        root / "okt_2026.csv",
        root / "data" / "okt_2026.csv",
        root / "data" / "okt 2026.csv",
    ]
    path_2025 = next((p for p in candidates_2025 if p.exists()), None)
    path_2026 = next((p for p in candidates_2026 if p.exists()), None)
    return path_2025, path_2026


def generate_mock_dataset(seed: int = 42) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Generate a realistic single-store (TAMAN SURYA) mock dataset covering all root causes."""
    rng = np.random.default_rng(seed)
    store_cd, store_nm = "4009", "TAMAN SURYA"
    categories = [
        ("11", "Biscuit/Snacks"),
        ("12", "Beverages"),
        ("15", "Dairy & Chilled"),
        ("21", "Personal Care"),
        ("24", "Household Cleaning"),
        ("30", "Instant Noodles & Staples"),
    ]
    vendors = [
        ("10028", "LOTTE INDONESIA PT"),
        ("10114", "INDOFOOD CBP SUKSES MAKMUR"),
        ("10205", "UNILEVER INDONESIA TBK"),
        ("10332", "ULTRAJAYA MILK INDUSTRY"),
        ("10450", "MAYORA INDAH TBK"),
    ]
    trade_types = ["Direct purchase", "Puchase of sale portion"]

    rows_2025: list[dict[str, Any]] = []
    rows_2026: list[dict[str, Any]] = []

    n_skus = 120
    for idx in range(n_skus):
        cat_cd, cat_nm = categories[idx % len(categories)]
        ven_cd, ven_nm = vendors[idx % len(vendors)]
        trade_type = trade_types[idx % len(trade_types)]
        prod_cd = f"1-{100000 + idx}-000"
        barcode = f"899{1000000000 + idx}"
        prod_nm = f"{cat_nm.split('/')[0].upper()} ITEM {idx + 1:03d} {['100G', '250ML', '500G', '1L'][idx % 4]}"
        spec = ["100G", "250ML", "500G", "1L"][idx % 4]

        base_price = float(rng.integers(5, 85) * 1000)
        qty_25 = int(rng.integers(25, 280))
        disc_rate_25 = float(rng.choice([0.0, 0.05, 0.10, 0.15]))
        tot_amt_25 = qty_25 * base_price
        disc_amt_25 = round(tot_amt_25 * disc_rate_25)
        net_25 = round((tot_amt_25 - disc_amt_25) / 1.11)
        vat_25 = (tot_amt_25 - disc_amt_25) - net_25
        cost_25 = round(net_25 * float(rng.uniform(0.68, 0.80)))
        profit_25 = net_25 - cost_25
        pur_qty2_25 = int(qty_25 * float(rng.uniform(0.8, 1.3)))
        stk_25 = int(rng.integers(20, 150))

        rows_2025.append(
            {
                "Store": store_cd,
                "Str nm": store_nm,
                "cat-1": cat_cd,
                "cat-1 nm": cat_nm,
                "Prod cd": prod_cd,
                "Barcode": barcode,
                "Prod nm": prod_nm,
                "Spec": spec,
                "Trade type": trade_type,
                "Vendor": ven_cd,
                "Ven nm": ven_nm,
                "Sale qty": qty_25,
                "Tot sale amt": tot_amt_25,
                "Sale d/c": disc_amt_25,
                "Sale vat": vat_25,
                "Net sale": net_25,
                "NetSaleAmt/SaleQty": round(net_25 / max(qty_25, 1)),
                "Sale cost": cost_25,
                "Profit amt": profit_25,
                "Adj Profit amt": profit_25,
                "Profit rt": round((profit_25 / max(net_25, 1)) * 100, 2),
                "Adj Profit rt": round((profit_25 / max(net_25, 1)) * 100, 2),
                "Begin qty": stk_25 + qty_25 - pur_qty2_25,
                "Pur qty": pur_qty2_25,
                "Pur qty2": pur_qty2_25,
                "Stk qty": stk_25,
                "Stk-adj qty": 0,
                "Stri Qty": 0,
                "Stro Qty": 0,
            }
        )

        # Assign scenario for 2026 so every root cause and growth bucket is represented
        scenario = idx % 6
        if scenario == 0:
            # Discontinued / Zero Sale (either omitted or 0 qty)
            if idx % 12 == 0:
                continue  # Omitted in 2026 file to test outer merge detection
            qty_26 = 0
            price_26 = base_price
            disc_rate_26 = disc_rate_25
            pur_qty2_26 = 0
            stk_26 = 0
        elif scenario == 1:
            # Out of Stock / Supply Issue
            qty_26 = max(1, int(qty_25 * rng.uniform(0.25, 0.65)))
            price_26 = base_price
            disc_rate_26 = disc_rate_25
            if idx % 2 == 0:
                stk_26 = 0
                pur_qty2_26 = int(pur_qty2_25 * 0.7)
            else:
                stk_26 = int(rng.integers(2, 15))
                pur_qty2_26 = int(pur_qty2_25 * 0.2)
        elif scenario == 2:
            # Price Hike Impact (> 5% ASP increase)
            qty_26 = max(1, int(qty_25 * rng.uniform(0.45, 0.75)))
            price_26 = round(base_price * float(rng.uniform(1.08, 1.22)))
            disc_rate_26 = disc_rate_25
            pur_qty2_26 = pur_qty2_25
            stk_26 = int(rng.integers(30, 140))
        elif scenario == 3:
            # Promo / Discount Reduction (discount drops while ASP increase stays <= 5%)
            qty_26 = max(1, int(qty_25 * rng.uniform(0.55, 0.85)))
            price_26 = round(base_price * 0.97)
            disc_rate_25_eff = max(disc_rate_25, 0.05)
            rows_2025[-1]["Sale d/c"] = round(tot_amt_25 * disc_rate_25_eff)
            rows_2025[-1]["Net sale"] = round((tot_amt_25 - rows_2025[-1]["Sale d/c"]) / 1.11)
            rows_2025[-1]["Profit amt"] = rows_2025[-1]["Net sale"] - cost_25
            disc_rate_26 = 0.0
            pur_qty2_26 = pur_qty2_25
            stk_26 = int(rng.integers(25, 130))
        elif scenario == 4:
            # Organic Demand Drop
            qty_26 = max(1, int(qty_25 * rng.uniform(0.45, 0.82)))
            price_26 = base_price
            disc_rate_26 = disc_rate_25
            pur_qty2_26 = pur_qty2_25
            stk_26 = int(rng.integers(40, 180))
        else:
            # Growth / Stable
            qty_26 = int(qty_25 * rng.uniform(1.05, 1.45))
            price_26 = base_price
            disc_rate_26 = disc_rate_25
            pur_qty2_26 = int(qty_25 * 1.2)
            stk_26 = int(rng.integers(35, 160))

        tot_amt_26 = qty_26 * price_26
        disc_amt_26 = round(tot_amt_26 * disc_rate_26)
        net_26 = round((tot_amt_26 - disc_amt_26) / 1.11)
        vat_26 = (tot_amt_26 - disc_amt_26) - net_26
        cost_26 = round(net_26 * float(rng.uniform(0.68, 0.80)))
        profit_26 = net_26 - cost_26

        rows_2026.append(
            {
                "Store": store_cd,
                "Str nm": store_nm,
                "cat-1": cat_cd,
                "cat-1 nm": cat_nm,
                "Prod cd": prod_cd,
                "Barcode": barcode,
                "Prod nm": prod_nm,
                "Spec": spec,
                "Trade type": trade_type,
                "Vendor": ven_cd,
                "Ven nm": ven_nm,
                "Sale qty": qty_26,
                "Tot sale amt": tot_amt_26,
                "Sale d/c": disc_amt_26,
                "Sale vat": vat_26,
                "Net sale": net_26,
                "NetSaleAmt/SaleQty": round(net_26 / max(qty_26, 1)) if qty_26 > 0 else 0,
                "Sale cost": cost_26,
                "Profit amt": profit_26,
                "Adj Profit amt": profit_26,
                "Profit rt": round((profit_26 / max(net_26, 1)) * 100, 2) if net_26 > 0 else 0.0,
                "Adj Profit rt": round((profit_26 / max(net_26, 1)) * 100, 2) if net_26 > 0 else 0.0,
                "Begin qty": stk_26 + qty_26 - pur_qty2_26,
                "Pur qty": pur_qty2_26,
                "Pur qty2": pur_qty2_26,
                "Stk qty": stk_26,
                "Stk-adj qty": 0,
                "Stri Qty": 0,
                "Stro Qty": 0,
            }
        )

    return pd.DataFrame(rows_2025), pd.DataFrame(rows_2026)


def aggregate_period(df: pd.DataFrame) -> pd.DataFrame:
    """Aggregate numeric metrics by composite ERP hierarchy key for a single period."""
    agg_spec: dict[str, str] = {col: "sum" for col in SUM_NUMERIC_COLS}
    for col in RATE_NUMERIC_COLS:
        agg_spec[col] = "mean"

    grouped = df.groupby(KEY_COLS, as_index=False, dropna=False).agg(agg_spec)
    return grouped


def _safe_growth_pct(current: pd.Series, baseline: pd.Series) -> pd.Series:
    """Compute YoY growth % safely handling zero baseline values."""
    diff = current - baseline
    return np.where(
        baseline > 0,
        (diff / baseline) * 100.0,
        np.where(current > 0, 100.0, np.where(current < 0, -100.0, 0.0)),
    )


def process_yoy_degrowth(df_2025_raw: pd.DataFrame, df_2026_raw: pd.DataFrame) -> pd.DataFrame:
    """Clean, aggregate, outer-merge Okt 2025 & Okt 2026 data, compute YoY metrics and root-cause tags."""
    df_25 = aggregate_period(clean_dataframe(df_2025_raw))
    df_26 = aggregate_period(clean_dataframe(df_2026_raw))

    merged = pd.merge(
        df_25,
        df_26,
        on=KEY_COLS,
        how="outer",
        suffixes=("_2025", "_2026"),
    )

    # Fill numeric NaNs introduced by outer merge with 0
    for col in ALL_NUMERIC_COLS:
        for suffix in ("_2025", "_2026"):
            col_name = f"{col}{suffix}"
            if col_name in merged.columns:
                merged[col_name] = merged[col_name].fillna(0.0)
            else:
                merged[col_name] = 0.0

    # YoY differences & growth rates
    merged["Net Sale Diff"] = merged["Net sale_2026"] - merged["Net sale_2025"]
    merged["Net Sale Growth %"] = _safe_growth_pct(merged["Net sale_2026"], merged["Net sale_2025"])

    merged["Sale Qty Diff"] = merged["Sale qty_2026"] - merged["Sale qty_2025"]
    merged["Sale Qty Growth %"] = _safe_growth_pct(merged["Sale qty_2026"], merged["Sale qty_2025"])

    merged["Profit Diff"] = merged["Profit amt_2026"] - merged["Profit amt_2025"]

    # Average Selling Price (ASP) = Net sale / Sale qty
    merged["ASP_2025"] = np.where(
        merged["Sale qty_2025"] > 0,
        merged["Net sale_2025"] / merged["Sale qty_2025"],
        0.0,
    )
    merged["ASP_2026"] = np.where(
        merged["Sale qty_2026"] > 0,
        merged["Net sale_2026"] / merged["Sale qty_2026"],
        0.0,
    )
    merged["ASP Change %"] = np.where(
        (merged["ASP_2025"] > 0) & (merged["Sale qty_2026"] > 0),
        ((merged["ASP_2026"] - merged["ASP_2025"]) / merged["ASP_2025"]) * 100.0,
        0.0,
    )

    # Discount ratios (Sale d/c / Tot sale amt)
    merged["Discount Ratio 2025"] = np.where(
        merged["Tot sale amt_2025"] > 0,
        merged["Sale d/c_2025"] / merged["Tot sale amt_2025"],
        0.0,
    )
    merged["Discount Ratio 2026"] = np.where(
        merged["Tot sale amt_2026"] > 0,
        merged["Sale d/c_2026"] / merged["Tot sale amt_2026"],
        0.0,
    )

    # Purchase qty2 YoY drop check
    pur_drop_gt_50 = (merged["Pur qty2_2025"] > 0) & (
        merged["Pur qty2_2026"] < (merged["Pur qty2_2025"] * 0.5)
    )

    merged["Is Active"] = (
        (merged["Sale qty_2025"] > 0)
        | (merged["Sale qty_2026"] > 0)
        | (merged["Net sale_2025"] > 0)
        | (merged["Net sale_2026"] > 0)
    )
    merged["Is Degrowth"] = merged["Net Sale Diff"] < 0

    # Priority-based Root-Cause Tagging for degrowth items (Net Sale Diff < 0)
    is_degrowth = merged["Is Degrowth"]
    cond_zero_sale = is_degrowth & (merged["Sale qty_2026"] <= 0)
    cond_oos_supply = is_degrowth & ((merged["Stk qty_2026"] <= 0) | pur_drop_gt_50)
    cond_price_hike = is_degrowth & (merged["ASP_2025"] > 0) & (merged["ASP_2026"] > merged["ASP_2025"] * 1.05)
    cond_promo_cut = is_degrowth & ((merged["Discount Ratio 2025"] - merged["Discount Ratio 2026"]) > 1e-6)
    cond_organic = is_degrowth

    merged["Root-Cause Tag"] = np.select(
        [
            cond_zero_sale,
            cond_oos_supply,
            cond_price_hike,
            cond_promo_cut,
            cond_organic,
        ],
        ROOT_CAUSE_ORDER,
        default=GROWTH_TAG,
    )

    return merged


def export_degrowth_to_excel(
    df_degrowth: pd.DataFrame,
    summary_metrics: dict[str, Any],
) -> bytes:
    """Export filtered degrowth table and executive summary to a formatted .xlsx workbook."""
    export_cols = [
        "Prod cd",
        "Prod nm",
        "Store",
        "Str nm",
        "cat-1 nm",
        "Ven nm",
        "Trade type",
        "Net sale_2025",
        "Net sale_2026",
        "Net Sale Diff",
        "Net Sale Growth %",
        "Sale qty_2025",
        "Sale qty_2026",
        "Sale Qty Diff",
        "Sale Qty Growth %",
        "Profit Diff",
        "ASP_2025",
        "ASP_2026",
        "ASP Change %",
        "Stk qty_2026",
        "Root-Cause Tag",
    ]
    available_cols = [c for c in export_cols if c in df_degrowth.columns]
    export_df = df_degrowth[available_cols].copy()
    rename_display = {
        "Net sale_2025": "Net sale 2025",
        "Net sale_2026": "Net sale 2026",
        "Sale qty_2025": "Sale qty 2025",
        "Sale qty_2026": "Sale qty 2026",
        "ASP_2025": "ASP 2025",
        "ASP_2026": "ASP 2026",
        "Stk qty_2026": "Stk qty 2026",
    }
    export_df = export_df.rename(columns=rename_display)
    if "Net Sale Diff" in export_df.columns:
        export_df = export_df.sort_values("Net Sale Diff", ascending=True)

    # Root-cause summary table
    if not df_degrowth.empty:
        rc_summary = (
            df_degrowth.groupby("Root-Cause Tag", as_index=False)
            .agg(
                Jumlah_SKU=("Prod cd", "count"),
                Lost_Sales=("Net Sale Diff", "sum"),
                Profit_Impact=("Profit Diff", "sum"),
            )
            .sort_values("Lost_Sales", ascending=True)
        )
        rc_summary = rc_summary.rename(
            columns={
                "Jumlah_SKU": "Jumlah SKU",
                "Lost_Sales": "Total Lost Sales",
                "Profit_Impact": "Total Profit Impact",
            }
        )
    else:
        rc_summary = pd.DataFrame(columns=["Root-Cause Tag", "Jumlah SKU", "Total Lost Sales", "Total Profit Impact"])

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        # Sheet 1: Executive Summary
        kpi_rows = [
            ("Total Net Sale Okt 2025 (Baseline)", summary_metrics.get("net_sale_2025", 0.0)),
            ("Total Net Sale Okt 2026 (Current)", summary_metrics.get("net_sale_2026", 0.0)),
            ("Pertumbuhan Net Sale YoY (%)", summary_metrics.get("net_sale_delta_pct", 0.0) / 100.0),
            ("Total SKU Aktif", summary_metrics.get("active_skus", 0)),
            ("Total SKU Mengalami Degrowth", summary_metrics.get("degrowth_skus", 0)),
            ("Persentase SKU Degrowth (%)", summary_metrics.get("degrowth_sku_pct", 0.0) / 100.0),
            ("Total Lost Sales Value", summary_metrics.get("lost_sales_value", 0.0)),
            ("Total Profit Impact (Degrowth Items)", summary_metrics.get("profit_impact", 0.0)),
        ]
        kpi_df = pd.DataFrame(kpi_rows, columns=["Metrik Ringkasan", "Nilai"])
        kpi_df.to_excel(writer, sheet_name="Executive Summary", index=False, startrow=1)
        rc_summary.to_excel(writer, sheet_name="Executive Summary", index=False, startrow=len(kpi_df) + 4)

        # Sheet 2: Detail Item Degrowth
        export_df.to_excel(writer, sheet_name="Detail Item Degrowth", index=False)

        wb = writer.book
        header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)
        neg_font = Font(color="B91C1C", bold=False)
        thin_border = Border(
            left=Side(style="thin", color="E2E8F0"),
            right=Side(style="thin", color="E2E8F0"),
            top=Side(style="thin", color="E2E8F0"),
            bottom=Side(style="thin", color="E2E8F0"),
        )

        # Format Summary sheet
        ws_sum = writer.sheets["Executive Summary"]
        ws_sum["A1"] = "RINGKASAN EKSEKUTIF ANALISIS ITEM DEGROWTH (OKT 2025 VS OKT 2026)"
        ws_sum["A1"].font = Font(size=12, bold=True, color="0F172A")
        for cell in ws_sum[2]:
            cell.fill = header_fill
            cell.font = header_font
        for row_idx in range(3, 3 + len(kpi_df)):
            metric_label = ws_sum.cell(row=row_idx, column=1).value or ""
            val_cell = ws_sum.cell(row=row_idx, column=2)
            if "(%)" in str(metric_label):
                val_cell.number_format = "0.00%"
            elif "SKU" in str(metric_label):
                val_cell.number_format = "#,##0"
            else:
                val_cell.number_format = "#,##0"

        rc_header_row = len(kpi_df) + 5
        for cell in ws_sum[rc_header_row]:
            cell.fill = header_fill
            cell.font = header_font
        for row_idx in range(rc_header_row + 1, rc_header_row + 1 + len(rc_summary)):
            ws_sum.cell(row=row_idx, column=2).number_format = "#,##0"
            for col_idx in (3, 4):
                c = ws_sum.cell(row=row_idx, column=col_idx)
                c.number_format = "#,##0"
                if isinstance(c.value, (int, float)) and c.value < 0:
                    c.font = neg_font

        # Format Detail sheet
        ws_det = writer.sheets["Detail Item Degrowth"]
        ws_det.freeze_panes = "A2"
        for cell in ws_det[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        pct_cols = {"Net Sale Growth %", "Sale Qty Growth %", "ASP Change %"}
        num_cols = {
            "Net sale 2025",
            "Net sale 2026",
            "Net Sale Diff",
            "Sale qty 2025",
            "Sale qty 2026",
            "Sale Qty Diff",
            "Profit Diff",
            "ASP 2025",
            "ASP 2026",
            "Stk qty 2026",
        }
        col_headers = [c.value for c in ws_det[1]]
        for row in ws_det.iter_rows(min_row=2, max_row=ws_det.max_row):
            for idx, cell in enumerate(row):
                col_name = col_headers[idx]
                cell.border = thin_border
                if col_name in pct_cols:
                    cell.number_format = "0.00"
                elif col_name in num_cols:
                    cell.number_format = "#,##0"
                if isinstance(cell.value, (int, float)) and cell.value < 0:
                    cell.font = neg_font

        # Auto-fit column widths on both sheets
        for ws in (ws_sum, ws_det):
            for col in ws.columns:
                max_len = 0
                col_letter = get_column_letter(col[0].column)
                for cell in col:
                    val_str = str(cell.value or "")
                    if cell.row == 1 and ws == ws_sum:
                        continue
                    max_len = max(max_len, len(val_str))
                ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 48)

    buffer.seek(0)
    return buffer.getvalue()
