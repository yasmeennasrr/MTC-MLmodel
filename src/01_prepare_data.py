"""
01_prepare_data.py
------------------
Reads the raw Excel file, cleans it, and adds two columns we need later:

  month_index   : 1..24  (Jan 2024 = 1, Dec 2025 = 24)
  synthetic_day : 1..30  (the dataset has no day, so we create one per ORDER)

How synthetic days are made
  * Every order gets one day; all transaction lines of that order share it.
  * All months use the SAME rule: a fixed 30-day weight pattern
    (busier at the start and end of the month + a mild weekly rhythm).
  * Each month is drawn with its own random seed, so months follow the same
    pattern but are not copies of each other. Seeds are fixed -> reproducible.

Output: data/processed/order_items_clean.csv
"""

from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RAW_FILE = ROOT / "Order_Items_2024_2025_Final Version.xlsx"
OUT_FILE = ROOT / "data" / "processed" / "order_items_clean.csv"

DAYS_PER_MONTH = 30
BASE_SEED = 42

MONTHS = ["January", "February", "March", "April", "May", "June", "July",
          "August", "September", "October", "November", "December"]


def day_weights():
    """Fixed 30-day pattern shared by every month (non-uniform group sizes)."""
    days = np.arange(1, DAYS_PER_MONTH + 1)
    w = np.ones(DAYS_PER_MONTH)
    w += 0.35 * (days <= 5)                          # start-of-month restocking
    w += 0.25 * (days >= 26)                         # end-of-month push
    w += 0.15 * np.sin(2 * np.pi * days / 7)         # weekly rhythm
    return w / w.sum()


def assign_synthetic_days(df):
    weights = day_weights()
    orders = df[["Order ID", "month_index"]].drop_duplicates().sort_values("Order ID")
    parts = []
    for m, group in orders.groupby("month_index"):
        rng = np.random.default_rng(BASE_SEED + m)   # different seed per month
        g = group.copy()
        g["synthetic_day"] = rng.choice(np.arange(1, DAYS_PER_MONTH + 1),
                                        size=len(g), p=weights)
        parts.append(g)
    order_days = pd.concat(parts)[["Order ID", "synthetic_day"]]
    return df.merge(order_days, on="Order ID", how="left")


def main():
    df = pd.read_excel(RAW_FILE)
    print(f"Raw rows: {len(df):,}")

    # --- basic cleaning ---
    text_cols = df.select_dtypes("object").columns
    df[text_cols] = df[text_cols].apply(lambda s: s.str.strip())
    df = df.drop_duplicates(subset="Transaction ID")

    # 82 rows have no Unit Price -> rebuild it from Price Paid / Quantity
    missing = df["Unit Price"].isna() & (df["Quantity"] != 0)
    df.loc[missing, "Unit Price"] = (df.loc[missing, "Price Paid"]
                                     / df.loc[missing, "Quantity"]).round(2)
    df["Unit Price"] = df["Unit Price"].fillna(0)

    # Negative lines (returns/adjustments) are KEPT -> we model NET sales.
    print(f"Negative lines kept as returns/adjustments: {(df['Price Paid'] < 0).sum():,}")

    # --- time columns ---
    df["month_num"] = df["Month"].map({m: i + 1 for i, m in enumerate(MONTHS)})
    df["month_index"] = (df["Year"] - df["Year"].min()) * 12 + df["month_num"]

    # --- synthetic day per order ---
    df = assign_synthetic_days(df)

    OUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(OUT_FILE, index=False)
    print(f"Saved {len(df):,} rows -> {OUT_FILE.relative_to(ROOT)}")
    print(f"Orders: {df['Order ID'].nunique():,} | months: {df['month_index'].nunique()}")


if __name__ == "__main__":
    main()
