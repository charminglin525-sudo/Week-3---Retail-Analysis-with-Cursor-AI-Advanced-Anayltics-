"""
Week 3 — End-to-end anomaly detection pipeline (single-file version).

Usage example:
    python run_week3_anomaly.py --data-path ../../online_retail_II.xlsx
"""

from __future__ import annotations

import argparse
import subprocess
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns

try:
    import xlsxwriter  # noqa: F401
except ImportError:  # pragma: no cover
    print("xlsxwriter not found. Installing...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "xlsxwriter"])
    import xlsxwriter  # type: ignore  # noqa: F401

BASE_DIR = Path(__file__).resolve().parents[2]
DEFAULT_DATA_PATH = BASE_DIR / "online_retail_II.xlsx"
OUTPUT_DIR = Path(__file__).resolve().parent / "outputs"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# Data restrictions
SHEET_NAME = "Year 2010-2011"
START_DATE = pd.Timestamp("2011-01-01")
END_DATE = pd.Timestamp("2011-11-30")

sns.set_style("whitegrid")

FLAG_PRIORITY = {"High spike": 0, "Return spike": 1, "Moderate anomaly": 2, "Normal": 3}
FLAG_COLORS = {
    "High spike": "#d62728",
    "Return spike": "#1f77b4",
    "Moderate anomaly": "#ff7f0e",
    "Normal": "#2ca02c",
}

SEVERITY_COLORS = {
    "Spike >30": "#d73027",  # red
    "Spike >20": "#fc8d59",  # orange
    "Spike >10": "#fee090",  # yellow
    "Moderate anomaly": "#1a9850",  # green
    "Normal": "#9e9e9e",
}

REVENUE_SPIKE_THRESHOLDS = [30, 20, 10]
RETURN_SPIKE_THRESHOLDS = [0.30, 0.20, 0.10]


def categorize_revenue_spike(score: float | None) -> str:
    if pd.isna(score):
        return "Normal"
    if score > REVENUE_SPIKE_THRESHOLDS[0]:
        return "Spike >30"
    if score > REVENUE_SPIKE_THRESHOLDS[1]:
        return "Spike >20"
    if score > REVENUE_SPIKE_THRESHOLDS[2]:
        return "Spike >10"
    if score >= 2:
        return "Moderate anomaly"
    return "Normal"


def categorize_return_spike(ratio: float | None) -> str:
    if pd.isna(ratio):
        return "Normal"
    if ratio > RETURN_SPIKE_THRESHOLDS[0]:
        return "Spike >30"
    if ratio > RETURN_SPIKE_THRESHOLDS[1]:
        return "Spike >20"
    if ratio > RETURN_SPIKE_THRESHOLDS[2]:
        return "Spike >10"
    if ratio > 0:
        return "Moderate anomaly"
    return "Normal"

COLUMN_CANDIDATES: Dict[str, List[str]] = {
    "invoice": ["InvoiceNo", "Invoice No", "Invoice", "InvoiceNumber", "OrderID", "Order No", "發票", "訂單"],
    "quantity": ["Quantity", "Qty", "數量"],
    "date": ["InvoiceDate", "Invoice Date", "OrderDate", "Date", "日期"],
    "price": ["UnitPrice", "Unit Price", "Price", "單價", "價格"],
    "customer": ["CustomerID", "Customer ID", "Customer", "客戶", "會員"],
    "stock": ["StockCode", "Stock Code", "SKU", "商品", "Product"],
    "country": ["Country", "國家", "地區"],
    "description": ["Description", "產品", "商品描述", "品名"],
}


@dataclass(frozen=True)
class PipelineConfig:
    data_path: Path = DEFAULT_DATA_PATH
    top_customers: int = 50
    bubble_sample_size: int = 200
    histogram_bins: int = 40


@dataclass
class RetailColumns:
    invoice: str
    quantity: str
    date: str
    price: str
    customer: str
    stock: Optional[str] = None
    country: Optional[str] = None
    description: Optional[str] = None


def _locate_column(df: pd.DataFrame, keywords: List[str]) -> Optional[str]:
    lowered = [k.lower() for k in keywords]
    for col in df.columns:
        if any(key in col.lower() for key in lowered):
            return col
    return None


def detect_schema(df: pd.DataFrame) -> RetailColumns:
    schema = RetailColumns(
        invoice=_locate_column(df, COLUMN_CANDIDATES["invoice"]),
        quantity=_locate_column(df, COLUMN_CANDIDATES["quantity"]),
        date=_locate_column(df, COLUMN_CANDIDATES["date"]),
        price=_locate_column(df, COLUMN_CANDIDATES["price"]),
        customer=_locate_column(df, COLUMN_CANDIDATES["customer"]),
        stock=_locate_column(df, COLUMN_CANDIDATES["stock"]),
        country=_locate_column(df, COLUMN_CANDIDATES["country"]),
        description=_locate_column(df, COLUMN_CANDIDATES["description"]),
    )
    missing = [
        name
        for name, value in {
            "invoice": schema.invoice,
            "quantity": schema.quantity,
            "date": schema.date,
            "price": schema.price,
            "customer": schema.customer,
        }.items()
        if value is None
    ]
    if missing:
        raise ValueError(f"Dataset missing required columns: {missing}")
    return schema


def load_orders(path: Path) -> Tuple[pd.DataFrame, RetailColumns]:
    df = pd.read_excel(path, sheet_name=SHEET_NAME)
    df.columns = df.columns.str.strip()
    schema = detect_schema(df)
    df = df.copy()

    df[schema.date] = pd.to_datetime(df[schema.date], errors="coerce")
    df = df[df[schema.date].notna()]

    date_mask = df[schema.date].between(START_DATE, END_DATE)
    df = df[date_mask]
    if df.empty:
        raise ValueError("No rows remain after filtering to 2011/01–2011/11.")

    df["order_id"] = df[schema.invoice].astype(str).str.strip()

    customers = df[schema.customer].astype(str).str.strip().fillna("")
    guest_mask = (customers == "") | (customers.str.lower() == "nan")
    customers.loc[guest_mask] = "guest_" + df.loc[guest_mask, "order_id"]
    df[schema.customer] = customers

    df["revenue"] = df[schema.quantity] * df[schema.price]
    df["year_week"] = df[schema.date].dt.strftime("%G-%V")
    df["week_start"] = df[schema.date].dt.to_period("W-MON").dt.start_time
    return df, schema


def build_customer_weekly(df: pd.DataFrame, schema: RetailColumns) -> pd.DataFrame:
    grouped = (
        df.groupby([schema.customer, "year_week"])
        .agg(
            week_start=("week_start", "min"),
            weekly_orders=("order_id", pd.Series.nunique),
            weekly_revenue=("revenue", lambda x: x[x > 0].sum()),
            weekly_returns=("revenue", lambda x: x[x < 0].abs().sum()),
            net_revenue=("revenue", "sum"),
        )
        .reset_index()
        .rename(columns={schema.customer: "customer_id"})
    )
    grouped["weekly_revenue"] = grouped["weekly_revenue"].fillna(0.0)
    grouped["weekly_returns"] = grouped["weekly_returns"].fillna(0.0)
    grouped["return_ratio"] = np.where(
        grouped["weekly_revenue"] > 0,
        grouped["weekly_returns"] / grouped["weekly_revenue"],
        0.0,
    )
    grouped["return_ratio"] = grouped["return_ratio"].replace([np.inf, -np.inf], 0.0)
    cols = [
        "customer_id",
        "year_week",
        "week_start",
        "weekly_orders",
        "weekly_revenue",
        "weekly_returns",
        "net_revenue",
        "return_ratio",
    ]
    customer_weekly_df = grouped[cols].sort_values(["customer_id", "year_week"]).reset_index(drop=True)
    customer_weekly_df.name = "customer_weekly_df"
    return customer_weekly_df


def classify(score: float) -> str:
    if score > 3:
        return "High spike"
    if score < -3:
        return "Return spike"
    if 2 <= abs(score) <= 3:
        return "Moderate anomaly"
    return "Normal"


def score_anomalies(customer_weekly_df: pd.DataFrame) -> pd.DataFrame:
    stats = (
        customer_weekly_df.groupby("customer_id")["net_revenue"]
        .agg(["mean", "std"])
        .rename(columns={"mean": "customer_mean", "std": "customer_std"})
        .reset_index()
    )
    merged = customer_weekly_df.merge(stats, on="customer_id", how="left")
    merged["anomaly_score"] = np.where(
        merged["customer_std"] > 0,
        (merged["net_revenue"] - merged["customer_mean"]) / merged["customer_std"],
        0.0,
    )
    merged["anomaly_flag"] = merged["anomaly_score"].apply(classify)
    cols = [
        "customer_id",
        "year_week",
        "week_start",
        "weekly_orders",
        "weekly_revenue",
        "weekly_returns",
        "net_revenue",
        "return_ratio",
        "anomaly_score",
        "anomaly_flag",
    ]
    anomaly_df = merged[cols].sort_values(["year_week", "customer_id"]).reset_index(drop=True)
    anomaly_df.name = "customer_weekly_anomaly"
    return anomaly_df


def weekly_totals(anomaly_df: pd.DataFrame) -> pd.DataFrame:
    weekly = (
        anomaly_df.groupby(["year_week", "week_start"])
        .agg(
            weekly_net_revenue=("net_revenue", "sum"),
            total_returns=("weekly_returns", "sum"),
            total_revenue=("weekly_revenue", "sum"),
        )
        .reset_index()
    )
    weekly["weekly_return_ratio"] = np.where(
        weekly["total_revenue"] > 0,
        weekly["total_returns"] / weekly["total_revenue"],
        0.0,
    )
    dominance = (
        anomaly_df.groupby("year_week")["anomaly_flag"]
        .apply(lambda s: sorted(s.unique(), key=lambda x: FLAG_PRIORITY.get(x, 99))[0])
        .reset_index()
        .rename(columns={"anomaly_flag": "dominant_flag"})
    )
    revenue_spikes = (
        anomaly_df[anomaly_df["anomaly_flag"] == "High spike"]
        .groupby("year_week")["anomaly_score"]
        .max()
        .rename("revenue_spike_score")
    )
    return_spike_ratios = (
        anomaly_df[anomaly_df["anomaly_flag"] == "Return spike"]
        .groupby("year_week")["return_ratio"]
        .max()
        .rename("return_spike_ratio")
    )
    weekly = (
        weekly.merge(dominance, on="year_week", how="left")
        .merge(revenue_spikes, on="year_week", how="left")
        .merge(return_spike_ratios, on="year_week", how="left")
    )
    weekly["revenue_spike_category"] = weekly["revenue_spike_score"].apply(categorize_revenue_spike)
    weekly["return_spike_category"] = weekly["return_spike_ratio"].apply(categorize_return_spike)
    return weekly


def anomaly_summary(anomaly_df: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    summary = pd.DataFrame(
        {
            "metric": ["total_rows", "total_anomalies", "high_spikes", "return_spikes"],
            "value": [
                len(anomaly_df),
                int((anomaly_df["anomaly_flag"] != "Normal").sum()),
                int((anomaly_df["anomaly_flag"] == "High spike").sum()),
                int((anomaly_df["anomaly_flag"] == "Return spike").sum()),
            ],
        }
    )
    top_positive = anomaly_df.sort_values("anomaly_score", ascending=False).head(10)
    top_negative = anomaly_df.sort_values("anomaly_score", ascending=True).head(10)
    return summary, top_positive, top_negative


def save_excel(customer_weekly_df: pd.DataFrame, anomaly_df: pd.DataFrame, summary_df: pd.DataFrame) -> Path:
    excel_path = OUTPUT_DIR / "customer_weekly_anomaly.xlsx"
    with pd.ExcelWriter(excel_path, engine="xlsxwriter") as writer:
        customer_weekly_df.to_excel(writer, sheet_name="customer_weekly_df", index=False)
        anomaly_df.to_excel(writer, sheet_name="customer_weekly_anomaly", index=False)
        summary_df.to_excel(writer, sheet_name="summary", index=False)
    return excel_path


def save_and_show(fig: plt.Figure, filename: str) -> None:
    path = OUTPUT_DIR / filename
    fig.savefig(path, dpi=300, bbox_inches="tight")
    print(f"Saved figure: {path}")
    plt.show()


def plot_weekly_net_revenue(weekly_df: pd.DataFrame) -> None:
    fig, ax = plt.subplots(figsize=(12, 5))
    ax.plot(
        weekly_df["week_start"],
        weekly_df["weekly_net_revenue"],
        color="#1f77b4",
        label="Weekly Net Revenue",
    )
    severity_order = ["Spike >30", "Spike >20", "Spike >10", "Moderate anomaly"]
    for category in severity_order:
        subset = weekly_df[weekly_df["revenue_spike_category"] == category]
        if subset.empty:
            continue
        ax.scatter(
            subset["week_start"],
            subset["weekly_net_revenue"],
            color=SEVERITY_COLORS.get(category, "#555555"),
            s=90,
            label=category,
            zorder=5,
        )
    ax.set_title("Weekly Net Revenue Trend with Anomaly Highlights")
    ax.set_xlabel("Week")
    ax.set_ylabel("Net Revenue")
    ax.legend(bbox_to_anchor=(1.02, 1), loc="upper left")
    fig.tight_layout()
    save_and_show(fig, "weekly_net_revenue.png")


def plot_anomaly_heatmap(anomaly_df: pd.DataFrame, top_customers: int) -> None:
    top_ids = (
        anomaly_df.groupby("customer_id")["weekly_revenue"]
        .sum()
        .sort_values(ascending=False)
        .head(top_customers)
        .index
    )
    pivot = (
        anomaly_df[anomaly_df["customer_id"].isin(top_ids)]
        .pivot(index="customer_id", columns="year_week", values="anomaly_score")
        .fillna(0.0)
    )
    fig = plt.figure(figsize=(14, 10))
    sns.heatmap(pivot, cmap="RdBu_r", center=0, linewidths=0.3)
    plt.title(f"Customer-Level Anomaly Heatmap (Top {top_customers})")
    plt.xlabel("Year-Week")
    plt.ylabel("Customer ID")
    plt.tight_layout()
    save_and_show(fig, "anomaly_heatmap.png")


def plot_anomaly_histogram(anomaly_df: pd.DataFrame, bins: int) -> None:
    fig = plt.figure(figsize=(10, 5))
    sns.histplot(anomaly_df["anomaly_score"], bins=bins, color="#4c72b0")
    ymax = plt.ylim()[1]
    for thresh in [-3, -2, 2, 3]:
        color = "red" if abs(thresh) == 3 else "orange"
        plt.axvline(thresh, color=color, linestyle="--")
        plt.text(thresh, ymax * 0.95, f"Z={thresh}", color=color, ha="right" if thresh < 0 else "left")
    plt.title("Anomaly Score Histogram")
    plt.xlabel("Anomaly Score (Z-Score)")
    plt.ylabel("Frequency")
    plt.tight_layout()
    save_and_show(fig, "anomaly_score_histogram.png")


def plot_top_anomalies(top_positive: pd.DataFrame, top_negative: pd.DataFrame) -> None:
    fig, axes = plt.subplots(1, 2, figsize=(16, 6), sharey=True)
    sns.barplot(data=top_positive, x="anomaly_score", y="customer_id", hue="year_week", ax=axes[0], dodge=False)
    axes[0].set_title("Top 10 Highest Positive Anomalies")
    axes[0].set_xlabel("Anomaly Score")
    axes[0].set_ylabel("Customer ID")

    sns.barplot(data=top_negative, x="anomaly_score", y="customer_id", hue="year_week", ax=axes[1], dodge=False)
    axes[1].set_title("Top 10 Highest Negative Anomalies")
    axes[1].set_xlabel("Anomaly Score")
    axes[1].set_ylabel("")

    handles, labels = axes[0].get_legend_handles_labels()
    axes[0].legend_.remove()
    axes[1].legend(handles, labels, title="Year-Week", bbox_to_anchor=(1.02, 1), loc="upper left")
    fig.tight_layout()
    save_and_show(fig, "top_anomalies.png")


def plot_bubble_chart(anomaly_df: pd.DataFrame, sample_size: int) -> None:
    subset = (
        anomaly_df.assign(total_revenue=lambda d: d["weekly_revenue"].abs())
        .sort_values("total_revenue", ascending=False)
        .head(sample_size)
    )
    fig = plt.figure(figsize=(12, 6))
    plt.scatter(
        subset["weekly_orders"],
        subset["net_revenue"],
        s=(subset["anomaly_score"].abs() + 0.1) * 200,
        c=subset["anomaly_flag"].map(FLAG_COLORS),
        alpha=0.7,
    )
    plt.title("Bubble Chart of Weekly Customer Activity")
    plt.xlabel("Weekly Orders")
    plt.ylabel("Net Revenue")
    plt.tight_layout()
    save_and_show(fig, "bubble_chart.png")


def plot_return_ratio_trend(weekly_df: pd.DataFrame) -> None:
    fig, ax = plt.subplots(figsize=(12, 5))
    ax.plot(
        weekly_df["week_start"],
        weekly_df["weekly_return_ratio"],
        color="#9467bd",
        label="Return Ratio",
    )
    severity_order = ["Spike >30", "Spike >20", "Spike >10", "Moderate anomaly"]
    for category in severity_order:
        subset = weekly_df[weekly_df["return_spike_category"] == category]
        if subset.empty:
            continue
        ax.scatter(
            subset["week_start"],
            subset["weekly_return_ratio"],
            color=SEVERITY_COLORS.get(category, "#555555"),
            s=90,
            label=category,
            zorder=5,
        )
    ax.set_title("Weekly Return Ratio Trend")
    ax.set_xlabel("Week")
    ax.set_ylabel("Return Ratio")
    ax.legend(bbox_to_anchor=(1.02, 1), loc="upper left")
    fig.tight_layout()
    save_and_show(fig, "weekly_return_ratio.png")


def print_reports(anomaly_df: pd.DataFrame, weekly_df: pd.DataFrame) -> None:
    total_anomalies = int((anomaly_df["anomaly_flag"] != "Normal").sum())
    high_spikes = int((anomaly_df["anomaly_flag"] == "High spike").sum())
    return_spikes = int((anomaly_df["anomaly_flag"] == "Return spike").sum())

    print("\n--- customer_weekly_anomaly head ---")
    print(anomaly_df.head())
    print("\n--- Summary ---")
    print(f"Total anomaly rows: {total_anomalies:,}")
    print(f"High spikes: {high_spikes:,}")
    print(f"Return spikes: {return_spikes:,}")

    anomaly_weeks = weekly_df[weekly_df["dominant_flag"] != "Normal"]
    summary_table = anomaly_weeks.sort_values("week_start").head(10)[
        ["year_week", "week_start", "weekly_net_revenue", "weekly_return_ratio", "dominant_flag"]
    ]
    print("\n--- 10-Week Anomaly Summary ---")
    if summary_table.empty:
        print("No anomaly weeks detected.")
    else:
        print(summary_table.to_string(index=False))


def run_pipeline(config: PipelineConfig) -> None:
    print("Loading dataset...")
    raw_df, schema = load_orders(config.data_path)
    print(f"Detected schema: {schema}")

    print("Building customer_weekly_df...")
    customer_weekly_df = build_customer_weekly(raw_df, schema)
    print(customer_weekly_df.head())

    print("Computing anomaly scores...")
    anomaly_df = score_anomalies(customer_weekly_df)
    summary_df, top_positive, top_negative = anomaly_summary(anomaly_df)

    excel_path = save_excel(customer_weekly_df, anomaly_df, summary_df)
    print(f"Excel report saved to {excel_path}")

    weekly_df = weekly_totals(anomaly_df)

    print("Generating visualizations...")
    plot_weekly_net_revenue(weekly_df)
    plot_anomaly_heatmap(anomaly_df, config.top_customers)
    plot_anomaly_histogram(anomaly_df, config.histogram_bins)
    plot_top_anomalies(top_positive, top_negative)
    plot_bubble_chart(anomaly_df, config.bubble_sample_size)
    plot_return_ratio_trend(weekly_df)

    print_reports(anomaly_df, weekly_df)


def parse_args() -> PipelineConfig:
    parser = argparse.ArgumentParser(description="Single-file anomaly detection pipeline.")
    parser.add_argument("--data-path", type=Path, default=DEFAULT_DATA_PATH, help="Path to online_retail_II.xlsx")
    parser.add_argument("--top-customers", type=int, default=50)
    parser.add_argument("--bubble-sample-size", type=int, default=200)
    parser.add_argument("--histogram-bins", type=int, default=40)
    args = parser.parse_args()
    return PipelineConfig(
        data_path=args.data_path,
        top_customers=args.top_customers,
        bubble_sample_size=args.bubble_sample_size,
        histogram_bins=args.histogram_bins,
    )


if __name__ == "__main__":
    cfg = parse_args()
    run_pipeline(cfg)

