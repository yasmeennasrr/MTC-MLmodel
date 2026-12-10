"""
04_eda.py
---------
Exploratory Data Analysis. Reads the SQL views and answers:
  1. How do sales develop over time? (trend, seasonality, 2024 vs 2025)
  2. Which categories and products drive revenue? Where are returns highest?
  3. How concentrated is revenue across customers?
  4. What does a typical order look like?

Outputs: charts in outputs/figures/eda_*.png, tables in outputs/tables/eda_*.csv
"""

from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd

import plot_style as ps
from db_config import get_engine

ps.apply()

ROOT = Path(__file__).resolve().parents[1]
FIG_DIR = ROOT / "outputs" / "figures"
TAB_DIR = ROOT / "outputs" / "tables"
MONTH_ABBR = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def save(fig_name):
    plt.tight_layout()
    plt.savefig(FIG_DIR / fig_name, dpi=150)
    plt.close()


def sales_over_time(engine):
    m = pd.read_sql("SELECT * FROM v_monthly_trend ORDER BY month_index", engine)
    m.to_csv(TAB_DIR / "eda_monthly_trend.csv", index=False)

    # gross vs returns vs net
    fig, ax = plt.subplots(figsize=(10, 4))
    ax.plot(m.month_index, m.gross_sales, label="Gross sales", marker="o", color=ps.GREEN_LIGHT)
    ax.plot(m.month_index, m.net_sales, label="Net sales", marker="o", color=ps.GREEN)
    ax.bar(m.month_index, m.returns_value, color=ps.CORAL, alpha=0.8, label="Returns")
    ax.yaxis.set_major_formatter(ps.thousands)
    ax.axhline(0, color="black", lw=0.5)
    ax.set_xticks(m.month_index)
    ax.set_xticklabels([f"{MONTH_ABBR[i-1]}\n{y}" if i == 1 else MONTH_ABBR[i-1]
                        for i, y in zip(m.month_num, m.year)], fontsize=7)
    ax.set_title("Monthly sales: gross, returns and net"); ax.legend()
    save("eda_monthly_sales.png")

    # 2024 vs 2025 by calendar month
    pivot = m.pivot(index="month_num", columns="year", values="net_sales")
    fig, ax = plt.subplots(figsize=(8, 4.85))
    ax.plot(MONTH_ABBR, pivot[2024], marker="o", lw=2.5, color=ps.GREY, label="2024")
    ax.plot(MONTH_ABBR, pivot[2025], marker="o", lw=2.5, color=ps.GREEN, label="2025")
    ax.yaxis.set_major_formatter(ps.thousands)
    ax.set_title("Net sales by month: 2024 vs 2025"); ax.legend()
    save("eda_yoy_monthly.png")

    # returns per month, last 4 months highlighted
    fig, ax = plt.subplots(figsize=(8, 4.85))
    colors = [ps.CORAL if i >= 21 else ps.GREY for i in m.month_index]
    bars = ax.bar(m.month_index, -m.returns_value, color=colors)
    for b, i in zip(bars, m.month_index):
        if i >= 21:
            ax.text(b.get_x() + b.get_width() / 2, b.get_height(), f"{b.get_height() / 1000:.0f}K",
                    ha="center", va="bottom", color=ps.CORAL, fontweight="bold", fontsize=10)
    ax.set_xticks(m.month_index)
    ax.set_xticklabels([f"{MONTH_ABBR[i-1]}\n{y}" if i == 1 else MONTH_ABBR[i-1][0]
                        for i, y in zip(m.month_num, m.year)], fontsize=9)
    ax.yaxis.set_major_formatter(ps.thousands)
    ax.set_title("Returns per month (Sep to Dec 2025 highlighted)")
    save("eda_monthly_returns.png")

    yearly = m.groupby("year")[["gross_sales", "returns_value", "net_sales", "n_orders"]].sum()
    yearly["return_rate_%"] = -yearly.returns_value / yearly.gross_sales * 100
    yearly.to_csv(TAB_DIR / "eda_yearly_summary.csv")
    print("Yearly summary:\n", yearly.round(1))
    print(f"Net sales change 2025 vs 2024: {(yearly.net_sales[2025] / yearly.net_sales[2024] - 1) * 100:+.1f}%")
    print(f"Best month: {m.loc[m.net_sales.idxmax(), 'month_index']} | "
          f"worst month: {m.loc[m.net_sales.idxmin(), 'month_index']}")


def categories_and_products(engine):
    c = pd.read_sql("SELECT * FROM v_category_sales ORDER BY net_sales DESC", engine)
    c["share_%"] = c.net_sales / c.net_sales.sum() * 100
    c["return_rate_%"] = -c.returns_value / c.gross_sales * 100
    c.to_csv(TAB_DIR / "eda_category_sales.csv", index=False)
    print("\nTop 5 categories by net sales:\n",
          c[["category_name", "net_sales", "share_%", "return_rate_%"]].head(5).round(1).to_string(index=False))

    top = c.head(10).iloc[::-1]
    plt.figure(figsize=(8, 5))
    plt.barh(top.category_name, top.net_sales, color=ps.GREEN)
    plt.gca().xaxis.set_major_formatter(ps.thousands); plt.grid(axis="x"); plt.grid(axis="y", visible=False)
    plt.title("Top 10 categories by net sales")
    save("eda_top_categories.png")

    rr = c[c.gross_sales > c.gross_sales.sum() * 0.005].sort_values("return_rate_%").tail(10)
    plt.figure(figsize=(8, 5))
    plt.barh(rr.category_name, rr["return_rate_%"], color=ps.CORAL)
    plt.grid(axis="x"); plt.grid(axis="y", visible=False)
    plt.title("Highest return rates (returns as % of gross sales)")
    save("eda_category_return_rates.png")

    p = pd.read_sql("SELECT * FROM v_product_sales ORDER BY net_sales DESC", engine)
    p.to_csv(TAB_DIR / "eda_product_sales.csv", index=False)
    top_p = p.head(15).iloc[::-1]
    plt.figure(figsize=(9, 6))
    plt.barh(top_p.product_name.str[:45], top_p.net_sales, color=ps.GREEN)
    plt.gca().xaxis.set_major_formatter(ps.thousands); plt.grid(axis="x"); plt.grid(axis="y", visible=False)
    plt.title("Top 15 products by net sales")
    save("eda_top_products.png")
    top20_share = p.net_sales.head(20).sum() / p.net_sales.sum() * 100
    print(f"Top 20 of {len(p)} products = {top20_share:.1f}% of net sales")


def customers(engine):
    cu = pd.read_sql("SELECT * FROM v_customer_features ORDER BY net_sales DESC", engine)
    cu["cum_share_%"] = cu.net_sales.cumsum() / cu.net_sales.sum() * 100
    cu.head(20).to_csv(TAB_DIR / "eda_top_customers.csv", index=False)

    n20 = int(len(cu) * 0.2)
    top20 = cu.net_sales.head(n20).sum() / cu.net_sales.sum() * 100
    non_positive = (cu.net_sales <= 0).sum()
    print(f"\nTop 20% of customers ({n20}) = {top20:.1f}% of net sales")
    print(f"Customers with zero/negative net sales: {non_positive} of {len(cu)}")

    plt.figure(figsize=(7, 4))
    plt.plot((cu.reset_index().index + 1) / len(cu) * 100, cu["cum_share_%"], color=ps.GREEN, lw=2.5)
    plt.axvline(20, ls="--", color=ps.GREY)
    plt.xlabel("% of customers (ranked by net sales)"); plt.ylabel("Cumulative % of net sales")
    plt.title("Customer concentration (Pareto curve)")
    save("eda_customer_pareto.png")


def orders(engine):
    o = pd.read_sql("SELECT order_net_sales, n_lines FROM v_order_totals", engine)
    print(f"\nOrders: {len(o):,} | median order value: {o.order_net_sales.median():,.0f} | "
          f"median lines per order: {o.n_lines.median():.0f}")
    print(f"Orders with net value <= 0 (return/credit orders): {(o.order_net_sales <= 0).sum():,}")
    pos = o[o.order_net_sales > 0]
    plt.figure(figsize=(7, 4))
    plt.hist(pos.order_net_sales.clip(upper=pos.order_net_sales.quantile(0.95)), bins=40, color=ps.GREEN)
    plt.title("Order value distribution (positive orders, top 5% capped)")
    plt.xlabel("Net order value")
    save("eda_order_value_distribution.png")


def main():
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    TAB_DIR.mkdir(parents=True, exist_ok=True)
    engine = get_engine()
    sales_over_time(engine)
    categories_and_products(engine)
    customers(engine)
    orders(engine)
    print(f"\nSaved EDA charts to {FIG_DIR.relative_to(ROOT)} and tables to {TAB_DIR.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
