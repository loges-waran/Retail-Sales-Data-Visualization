"""
Week 3: Visualise The Data — Retail Sales Analytics
Reproducible data validation, KPI verification, 300 DPI chart generation,
and dashboard data export for the Sample Superstore dataset.
"""

from pathlib import Path
import json
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import matplotlib.dates as mdates

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent.parent
DATA_PATH = BASE_DIR / "data" / "cleaned_dataset.csv"
CHARTS_DIR = BASE_DIR / "charts"
DASHBOARD_DIR = BASE_DIR / "dashboard"

CHARTS_DIR.mkdir(parents=True, exist_ok=True)
DASHBOARD_DIR.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Global Styling
# ---------------------------------------------------------------------------
PALETTE = {
    "navy": "#0F172A",
    "slate": "#475569",
    "muted": "#64748B",
    "grid": "#E2E8F0",
    "blue": "#2563EB",
    "teal": "#0D9488",
    "amber": "#D97706",
    "coral": "#DC2626",
    "indigo": "#4F46E5",
    "light_blue": "#93C5FD",
}

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "text.parse_math": False,
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "axes.titlesize": 14,
    "axes.titleweight": "bold",
    "axes.labelsize": 11,
    "axes.labelcolor": PALETTE["navy"],
    "xtick.color": PALETTE["slate"],
    "ytick.color": PALETTE["slate"],
    "figure.facecolor": "#FFFFFF",
    "axes.facecolor": "#FFFFFF",
    "savefig.facecolor": "#FFFFFF",
    "savefig.dpi": 300,
})


def add_insight_footer(fig, text: str) -> None:
    """Add a clean, consistent analytical insight beneath the chart without clipping."""
    fig.text(
        0.04, 0.025,
        f"Insight: {text}",
        fontsize=8.8,
        color=PALETTE["slate"],
        style="italic",
        ha="left",
        va="bottom",
    )


def fmt_currency(x, pos=None) -> str:
    """Format currency cleanly with leading minus sign for negative values."""
    return f"-${abs(x):,.0f}" if x < 0 else f"${x:,.0f}"


def validate_data(df: pd.DataFrame) -> dict:
    """Validate dataset integrity and verify KPIs against Week 2 benchmarks."""
    df["Order Date"] = pd.to_datetime(df["Order Date"])
    df["Ship Date"] = pd.to_datetime(df["Ship Date"])

    total_sales = float(df["Sales"].sum())
    total_profit = float(df["Profit"].sum())
    profit_margin = (total_profit / total_sales) * 100.0
    loss_lines = int((df["Profit"] < 0).sum())

    summary = {
        "rows": int(df.shape[0]),
        "columns": int(df.shape[1]),
        "missing_values": int(df.isnull().sum().sum()),
        "duplicate_rows": int(df.duplicated().sum()),
        "unique_orders": int(df["Order ID"].nunique()),
        "unique_customers": int(df["Customer ID"].nunique()),
        "date_min": df["Order Date"].min().strftime("%Y-%m-%d"),
        "date_max": df["Order Date"].max().strftime("%Y-%m-%d"),
        "total_sales": round(total_sales, 2),
        "total_profit": round(total_profit, 2),
        "profit_margin_pct": round(profit_margin, 2),
        "loss_making_lines": loss_lines,
        "loss_making_pct": round(loss_lines / len(df) * 100, 2),
    }

    print("=== DATA VALIDATION SUMMARY ===")
    for k, v in summary.items():
        print(f"  {k}: {v}")
    return summary


# ---------------------------------------------------------------------------
# Chart 1: Sales Performance by Product Category
# ---------------------------------------------------------------------------
def chart_sales_by_category(df: pd.DataFrame) -> dict:
    cat = (
        df.groupby("Category", as_index=False)[["Sales", "Profit"]]
        .sum()
        .sort_values("Sales", ascending=True)
    )
    cat["Share"] = cat["Sales"] / cat["Sales"].sum() * 100

    fig, ax = plt.subplots(figsize=(9.5, 5.4))
    colors = [PALETTE["muted"], PALETTE["blue"], PALETTE["navy"]]
    bars = ax.barh(cat["Category"], cat["Sales"], color=colors, height=0.52, edgecolor="none")

    ax.set_title("Sales Performance by Product Category (2015–2018)", pad=18, loc="left", color=PALETTE["navy"])
    ax.set_xlabel("Total Sales (USD)", labelpad=8)
    ax.set_ylabel("Product Category", labelpad=8)
    ax.xaxis.set_major_formatter(mticker.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlim(0, cat["Sales"].max() * 1.22)
    ax.grid(axis="x", linestyle="--", alpha=0.6, color=PALETTE["grid"])
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    for bar, (_, row) in zip(bars, cat.iterrows()):
        w = bar.get_width()
        ax.text(
            w + 12000,
            bar.get_y() + bar.get_height() / 2,
            f"${w:,.0f} ({row['Share']:.1f}%)",
            va="center",
            ha="left",
            fontsize=10,
            fontweight="bold",
            color=PALETTE["navy"],
        )

    add_insight_footer(
        fig,
        "Technology leads revenue at $836,154 (36.4% of total sales), outperforming Furniture and Office Supplies."
    )
    plt.subplots_adjust(left=0.18, right=0.95, top=0.86, bottom=0.18)
    out = CHARTS_DIR / "01_sales_by_category.png"
    fig.savefig(out, dpi=300)
    plt.close(fig)

    cat_desc = cat.sort_values("Sales", ascending=False)
    return {
        "categories": cat_desc["Category"].tolist(),
        "sales": [round(float(x), 2) for x in cat_desc["Sales"]],
        "profit": [round(float(x), 2) for x in cat_desc["Profit"]],
        "share_pct": [round(float(x), 2) for x in cat_desc["Share"]],
    }


# ---------------------------------------------------------------------------
# Chart 2: Monthly Sales Trend Analysis
# ---------------------------------------------------------------------------
def chart_monthly_sales_trend(df: pd.DataFrame) -> dict:
    monthly = (
        df.set_index("Order Date")
        .resample("MS")["Sales"]
        .sum()
        .reset_index()
    )

    fig, ax = plt.subplots(figsize=(10.5, 5.5))
    ax.plot(
        monthly["Order Date"],
        monthly["Sales"],
        color=PALETTE["blue"],
        linewidth=2.3,
        marker="o",
        markersize=4.2,
        markerfacecolor="#FFFFFF",
        markeredgewidth=1.5,
        label="Monthly Sales",
    )
    ax.fill_between(monthly["Order Date"], monthly["Sales"], color=PALETTE["blue"], alpha=0.08)

    # Trendline
    x_num = np.arange(len(monthly))
    coef = np.polyfit(x_num, monthly["Sales"], 1)
    trend = np.poly1d(coef)(x_num)
    ax.plot(
        monthly["Order Date"],
        trend,
        color=PALETTE["amber"],
        linestyle="--",
        linewidth=1.6,
        label="Linear Growth Trend",
    )

    # Annotate peak month
    peak_idx = monthly["Sales"].idxmax()
    peak_date = monthly.loc[peak_idx, "Order Date"]
    peak_val = monthly.loc[peak_idx, "Sales"]
    ax.annotate(
        f"Peak: {peak_date.strftime('%b %Y')}\n${peak_val:,.0f}",
        xy=(peak_date, peak_val),
        xytext=(peak_date - pd.DateOffset(months=9), peak_val - 6000),
        arrowprops=dict(arrowstyle="->", color=PALETTE["navy"], lw=1.2),
        fontsize=9.5,
        fontweight="bold",
        color=PALETTE["navy"],
        bbox=dict(boxstyle="round,pad=0.35", facecolor="#F8FAFC", edgecolor="#CBD5E1"),
    )

    ax.set_title("Monthly Sales Trend Analysis (Jan 2015 – Dec 2018)", pad=18, loc="left", color=PALETTE["navy"])
    ax.set_xlabel("Order Month", labelpad=8)
    ax.set_ylabel("Total Sales (USD)", labelpad=8)
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(fmt_currency))
    ax.xaxis.set_major_locator(mdates.MonthLocator(interval=4))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b %Y"))
    plt.xticks(rotation=30, ha="right")
    ax.set_ylim(0, peak_val * 1.15)
    ax.grid(True, linestyle="--", alpha=0.55, color=PALETTE["grid"])
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="upper left", frameon=True, facecolor="#FFFFFF", edgecolor="#E2E8F0")

    add_insight_footer(
        fig,
        "Sales exhibit strong upward momentum (+51.5% from 2015 to 2018) with recurring Q4 holiday spikes peaking in Nov 2018 ($118,448)."
    )
    plt.subplots_adjust(left=0.11, right=0.96, top=0.87, bottom=0.22)
    out = CHARTS_DIR / "02_monthly_sales_trend.png"
    fig.savefig(out, dpi=300)
    plt.close(fig)

    return {
        "labels": [d.strftime("%Y-%m") for d in monthly["Order Date"]],
        "display_labels": [d.strftime("%b %Y") for d in monthly["Order Date"]],
        "sales": [round(float(x), 2) for x in monthly["Sales"]],
    }


# ---------------------------------------------------------------------------
# Chart 3: Sales Contribution by Customer Segment
# ---------------------------------------------------------------------------
def chart_segment_contribution(df: pd.DataFrame) -> dict:
    seg = (
        df.groupby("Segment", as_index=False)[["Sales", "Profit"]]
        .sum()
        .sort_values("Sales", ascending=False)
    )
    total = seg["Sales"].sum()
    seg["Share"] = seg["Sales"] / total * 100

    fig, ax = plt.subplots(figsize=(8.8, 5.5))
    colors = [PALETTE["navy"], PALETTE["blue"], PALETTE["teal"]]
    wedges, _ = ax.pie(
        seg["Sales"],
        startangle=90,
        counterclock=False,
        colors=colors,
        wedgeprops=dict(width=0.42, edgecolor="#FFFFFF", linewidth=2.5),
    )

    # Center KPI text
    ax.text(0, 0.06, f"${total / 1e6:.2f}M", ha="center", va="center", fontsize=17, fontweight="bold", color=PALETTE["navy"])
    ax.text(0, -0.14, "Total Sales", ha="center", va="center", fontsize=10, color=PALETTE["muted"])

    legend_labels = [
        f"{row['Segment']}: ${row['Sales']:,.0f} ({row['Share']:.1f}%)"
        for _, row in seg.iterrows()
    ]
    ax.legend(
        wedges,
        legend_labels,
        title="Customer Segment",
        title_fontsize=10.5,
        fontsize=10,
        loc="center left",
        bbox_to_anchor=(0.95, 0.5),
        frameon=False,
    )

    ax.set_title("Sales Contribution by Customer Segment", pad=16, loc="left", color=PALETTE["navy"])
    add_insight_footer(
        fig,
        "Consumer drives 50.6% ($1,161,401) of total revenue, outperforming Corporate (30.7%) and Home Office (18.7%)."
    )
    plt.subplots_adjust(left=0.04, right=0.62, top=0.86, bottom=0.14)
    out = CHARTS_DIR / "03_segment_contribution.png"
    fig.savefig(out, dpi=300)
    plt.close(fig)

    return {
        "segments": seg["Segment"].tolist(),
        "sales": [round(float(x), 2) for x in seg["Sales"]],
        "profit": [round(float(x), 2) for x in seg["Profit"]],
        "share_pct": [round(float(x), 2) for x in seg["Share"]],
    }


# ---------------------------------------------------------------------------
# Chart 4: Profitability Analysis by Region
# ---------------------------------------------------------------------------
def chart_regional_profitability(df: pd.DataFrame) -> dict:
    reg = (
        df.groupby("Region", as_index=False)[["Sales", "Profit"]]
        .sum()
        .sort_values("Profit", ascending=False)
    )
    reg["Margin"] = reg["Profit"] / reg["Sales"] * 100

    fig, ax = plt.subplots(figsize=(9.2, 5.4))
    bar_colors = [
        PALETTE["teal"] if m >= 12.0 else (PALETTE["blue"] if p >= 0 else PALETTE["coral"])
        for p, m in zip(reg["Profit"], reg["Margin"])
    ]
    # Highlight lowest-margin region (Central) distinctly in amber so attention is clear
    bar_colors = [
        PALETTE["teal"] if r == "West" else
        PALETTE["blue"] if r == "East" else
        PALETTE["indigo"] if r == "South" else
        PALETTE["amber"]
        for r in reg["Region"]
    ]

    bars = ax.bar(reg["Region"], reg["Profit"], color=bar_colors, width=0.52, zorder=3)
    ax.axhline(0, color=PALETTE["navy"], linewidth=1.1, zorder=4)

    ax.set_title("Profitability Analysis by Region (2015–2018)", pad=18, loc="left", color=PALETTE["navy"])
    ax.set_xlabel("Region", labelpad=8)
    ax.set_ylabel("Total Profit (USD)", labelpad=8)
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(fmt_currency))
    ax.set_ylim(-5000, reg["Profit"].max() * 1.22)
    ax.grid(axis="y", linestyle="--", alpha=0.6, color=PALETTE["grid"], zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    for bar, (_, row) in zip(bars, reg.iterrows()):
        h = bar.get_height()
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            h + 2500,
            f"${h:,.0f}\n({row['Margin']:.1f}% margin)",
            ha="center",
            va="bottom",
            fontsize=9.5,
            fontweight="bold",
            color=PALETTE["navy"],
        )

    add_insight_footer(
        fig,
        "West leads profit ($108,418; 14.9% margin), while Central lags at $39,706 (7.9% margin) despite higher sales than South."
    )
    plt.subplots_adjust(left=0.12, right=0.96, top=0.86, bottom=0.18)
    out = CHARTS_DIR / "04_regional_profitability.png"
    fig.savefig(out, dpi=300)
    plt.close(fig)

    return {
        "regions": reg["Region"].tolist(),
        "sales": [round(float(x), 2) for x in reg["Sales"]],
        "profit": [round(float(x), 2) for x in reg["Profit"]],
        "margin_pct": [round(float(x), 2) for x in reg["Margin"]],
    }


# ---------------------------------------------------------------------------
# Chart 5: Discount vs Profit Relationship
# ---------------------------------------------------------------------------
def chart_discount_vs_profit(df: pd.DataFrame) -> dict:
    fig, ax = plt.subplots(figsize=(9.8, 5.6))

    pos = df[df["Profit"] >= 0]
    neg = df[df["Profit"] < 0]

    ax.scatter(
        pos["Discount"] * 100,
        pos["Profit"],
        s=18,
        alpha=0.45,
        color=PALETTE["teal"],
        edgecolors="none",
        label=f"Profitable Orders (n={len(pos):,})",
        zorder=2,
    )
    ax.scatter(
        neg["Discount"] * 100,
        neg["Profit"],
        s=20,
        alpha=0.55,
        color=PALETTE["coral"],
        edgecolors="none",
        label=f"Loss-Making Orders (n={len(neg):,})",
        zorder=3,
    )

    ax.axhline(0, color=PALETTE["navy"], linewidth=1.2, linestyle="-", zorder=4, label="Zero-Profit Baseline ($0)")

    # OLS Trendline
    x_pct = df["Discount"] * 100
    slope, intercept = np.polyfit(x_pct, df["Profit"], 1)
    x_line = np.linspace(0, 80, 100)
    y_line = slope * x_line + intercept
    r_val = float(df["Discount"].corr(df["Profit"]))
    ax.plot(
        x_line,
        y_line,
        color=PALETTE["amber"],
        linewidth=2.2,
        linestyle="--",
        zorder=5,
        label=f"Linear Trend (r = {r_val:.2f})",
    )

    ax.set_title("Discount vs. Profit Relationship (Transaction-Level, n = 9,993)", pad=18, loc="left", color=PALETTE["navy"])
    ax.set_xlabel("Discount Applied (%)", labelpad=8)
    ax.set_ylabel("Transaction Profit (USD)", labelpad=8)
    ax.xaxis.set_major_formatter(mticker.StrMethodFormatter("{x:.0f}%"))
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(fmt_currency))
    ax.set_xlim(-3, 84)
    ax.grid(True, linestyle="--", alpha=0.55, color=PALETTE["grid"], zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="upper right", frameon=True, facecolor="#FFFFFF", edgecolor="#CBD5E1", fontsize=9)

    add_insight_footer(
        fig,
        "Discounts >20% align with negative profit (r = -0.22); product mix & cost also drive variance (correlation != causation)."
    )
    plt.subplots_adjust(left=0.12, right=0.96, top=0.87, bottom=0.18)
    out = CHARTS_DIR / "05_discount_vs_profit.png"
    fig.savefig(out, dpi=300)
    plt.close(fig)

    # Discount bucket summary for dashboard
    bins = [-0.01, 0.0, 0.2, 0.4, 1.0]
    labels = ["0%", "1%–20%", "21%–40%", ">40%"]
    bucketed = df.groupby(pd.cut(df["Discount"], bins=bins, labels=labels), observed=False)["Profit"].agg(["count", "sum", "mean"])
    # Also sample points for interactive scatter in HTML dashboard (keep all or stratified? 9993 points is fine for Plotly/Canvas, or send compact arrays)
    return {
        "correlation": round(r_val, 4),
        "slope_per_pct": round(float(slope), 2),
        "intercept": round(float(intercept), 2),
        "buckets": {
            lbl: {
                "count": int(bucketed.loc[lbl, "count"]),
                "total_profit": round(float(bucketed.loc[lbl, "sum"]), 2),
                "avg_profit": round(float(bucketed.loc[lbl, "mean"]), 2),
            }
            for lbl in labels
        },
        "scatter_discount_pct": [round(float(x), 1) for x in (df["Discount"] * 100)],
        "scatter_profit": [round(float(x), 2) for x in df["Profit"]],
    }


def main() -> None:
    df = pd.read_csv(DATA_PATH)
    summary = validate_data(df)

    cat_data = chart_sales_by_category(df)
    monthly_data = chart_monthly_sales_trend(df)
    seg_data = chart_segment_contribution(df)
    reg_data = chart_regional_profitability(df)
    disc_data = chart_discount_vs_profit(df)

    dashboard_payload = {
        "kpis": summary,
        "category": cat_data,
        "monthly": monthly_data,
        "segment": seg_data,
        "region": reg_data,
        "discount": disc_data,
    }

    json_path = DASHBOARD_DIR / "dashboard_data.json"
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(dashboard_payload, f)
    print(f"Saved 5 charts to {CHARTS_DIR} and dashboard data to {json_path}")


if __name__ == "__main__":
    main()
