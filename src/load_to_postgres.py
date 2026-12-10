"""
load_to_postgres.py
-------------------
Builds the whole database in one go:
  1. creates the database (if it does not exist yet)
  2. runs 02_create_database.sql   -> empty tables
  3. imports data/processed/order_items_clean.csv into the tables
  4. runs 03_create_views.sql      -> analysis views

Run 01_prepare_data.py first.
"""

from pathlib import Path

import pandas as pd
from sqlalchemy import text

from db_config import DB_NAME, get_engine

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
CLEAN_FILE = ROOT / "data" / "processed" / "order_items_clean.csv"


def create_database_if_missing():
    engine = get_engine("postgres")
    with engine.connect().execution_options(isolation_level="AUTOCOMMIT") as conn:
        exists = conn.execute(text("SELECT 1 FROM pg_database WHERE datname = :n"),
                              {"n": DB_NAME}).scalar()
        if not exists:
            conn.execute(text(f'CREATE DATABASE "{DB_NAME}"'))
            print(f"Created database {DB_NAME}")


def run_sql_file(engine, filename):
    sql = (SRC / filename).read_text()
    with engine.begin() as conn:
        conn.exec_driver_sql(sql)
    print(f"Ran {filename}")


def load_tables(engine, df):
    customers = (df[["Customer ID", "Customer Name"]].drop_duplicates()
                 .rename(columns={"Customer ID": "customer_id", "Customer Name": "customer_name"}))

    categories = pd.DataFrame({"category_name": sorted(df["Category"].unique())})

    orders = (df[["Order ID", "Customer ID", "Year", "month_num", "month_index", "synthetic_day"]]
              .drop_duplicates()
              .rename(columns={"Order ID": "order_id", "Customer ID": "customer_id", "Year": "year"}))

    order_items = df[["Transaction ID", "Order ID", "Item Number",
                      "Quantity", "Unit Price", "Price Paid"]].rename(columns={
        "Transaction ID": "transaction_id", "Order ID": "order_id", "Item Number": "item_number",
        "Quantity": "quantity", "Unit Price": "unit_price", "Price Paid": "price_paid"})

    opts = dict(if_exists="append", index=False, method="multi", chunksize=5000)
    customers.to_sql("customers", engine, **opts)
    categories.to_sql("categories", engine, **opts)

    # products need the category_id that PostgreSQL generated
    cat_ids = pd.read_sql("SELECT category_id, category_name FROM categories", engine)
    products = (df[["Item Number", "Product", "Category", "Unit"]].drop_duplicates("Item Number")
                .merge(cat_ids, left_on="Category", right_on="category_name")
                .rename(columns={"Item Number": "item_number", "Product": "product_name", "Unit": "unit"})
                [["item_number", "product_name", "category_id", "unit"]])
    products.to_sql("products", engine, **opts)

    orders.to_sql("orders", engine, **opts)
    order_items.to_sql("order_items", engine, **opts)

    for name, t in [("customers", customers), ("categories", categories), ("products", products),
                    ("orders", orders), ("order_items", order_items)]:
        print(f"  {name:<12} {len(t):>8,} rows")


def main():
    create_database_if_missing()
    engine = get_engine()
    run_sql_file(engine, "02_create_database.sql")
    df = pd.read_csv(CLEAN_FILE)
    load_tables(engine, df)
    run_sql_file(engine, "03_create_views.sql")
    n = pd.read_sql("SELECT COUNT(*) AS n FROM v_rf_features", engine)["n"].iloc[0]
    print(f"Done. v_rf_features has {n} daily rows (expected 720).")


if __name__ == "__main__":
    main()
