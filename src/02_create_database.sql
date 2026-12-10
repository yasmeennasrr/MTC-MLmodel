-- 02_create_database.sql
-- Relational tables for the order-items dataset.
--   customers 1---* orders 1---* order_items *---1 products *---1 categories

DROP TABLE IF EXISTS order_items CASCADE;
DROP TABLE IF EXISTS orders      CASCADE;
DROP TABLE IF EXISTS products    CASCADE;
DROP TABLE IF EXISTS categories  CASCADE;
DROP TABLE IF EXISTS customers   CASCADE;

CREATE TABLE customers (
    customer_id    VARCHAR(20) PRIMARY KEY,
    customer_name  TEXT NOT NULL
);

CREATE TABLE categories (
    category_id    SERIAL PRIMARY KEY,
    category_name  TEXT UNIQUE NOT NULL
);

CREATE TABLE products (
    item_number    VARCHAR(20) PRIMARY KEY,
    product_name   TEXT NOT NULL,
    category_id    INT  NOT NULL REFERENCES categories(category_id),
    unit           VARCHAR(10)
);

CREATE TABLE orders (
    order_id       VARCHAR(20) PRIMARY KEY,
    customer_id    VARCHAR(20) NOT NULL REFERENCES customers(customer_id),
    year           INT NOT NULL,
    month_num      INT NOT NULL CHECK (month_num BETWEEN 1 AND 12),
    month_index    INT NOT NULL CHECK (month_index BETWEEN 1 AND 24),  -- Jan 2024 = 1
    synthetic_day  INT NOT NULL CHECK (synthetic_day BETWEEN 1 AND 30)  -- created in 01_prepare_data.py
);

CREATE TABLE order_items (
    transaction_id VARCHAR(20) PRIMARY KEY,
    order_id       VARCHAR(20) NOT NULL REFERENCES orders(order_id),
    item_number    VARCHAR(20) NOT NULL REFERENCES products(item_number),
    quantity       NUMERIC(12, 3),
    unit_price     NUMERIC(12, 3),
    price_paid     NUMERIC(14, 3)   -- negative = return / adjustment
);

CREATE INDEX idx_orders_time       ON orders (month_index, synthetic_day);
CREATE INDEX idx_order_items_order ON order_items (order_id);
