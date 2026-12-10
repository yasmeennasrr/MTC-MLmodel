-- 03_create_views.sql
-- Reusable views. Each one builds on the previous:
--   order_items  ->  v_order_totals  ->  v_daily_sales  ->  v_rf_features
--                                                   \->  v_ma_monthly_sales
--   Other views per analysis area: v_monthly_trend, v_category_sales, v_product_sales,
--   v_basket_items (market basket), v_customer_features (clustering)

-- 1) One row per ORDER: all transaction lines of an order summed together.
CREATE OR REPLACE VIEW v_order_totals AS
SELECT
    o.order_id,
    o.customer_id,
    o.year,
    o.month_num,
    o.month_index,
    o.synthetic_day,
    SUM(oi.price_paid)                                      AS order_net_sales,
    SUM(CASE WHEN oi.price_paid < 0 THEN oi.price_paid ELSE 0 END) AS order_returns,
    COUNT(*)                                                AS n_lines,
    SUM(oi.quantity)                                        AS total_quantity
FROM orders o
JOIN order_items oi ON oi.order_id = o.order_id
GROUP BY o.order_id, o.customer_id, o.year, o.month_num, o.month_index, o.synthetic_day;


-- 2) One row per DAY: all orders of a day summed together.
--    A full 24 x 30 calendar is generated so that a day with no orders
--    still appears (with 0 sales) and lag features stay aligned.
CREATE OR REPLACE VIEW v_daily_sales AS
WITH calendar AS (
    SELECT m AS month_index, d AS synthetic_day
    FROM generate_series(1, 24) AS m
    CROSS JOIN generate_series(1, 30) AS d
)
SELECT
    c.month_index,
    c.synthetic_day,
    (c.month_index - 1) * 30 + c.synthetic_day                AS day_index,      -- 1..720
    2024 + (c.month_index - 1) / 12                             AS year,
    MOD(c.month_index - 1, 12) + 1                              AS month_num,
    MOD(c.month_index - 1, 12) / 3 + 1                          AS quarter_num,
    COALESCE(SUM(t.order_net_sales), 0)                         AS net_sales,
    COALESCE(SUM(t.order_returns), 0)                           AS returns_value,
    COUNT(t.order_id)                                           AS n_orders,
    COUNT(DISTINCT t.customer_id)                               AS n_customers,
    COALESCE(SUM(t.n_lines), 0)                                 AS n_lines,
    COALESCE(SUM(t.total_quantity), 0)                          AS total_quantity
FROM calendar c
LEFT JOIN v_order_totals t
       ON t.month_index = c.month_index
      AND t.synthetic_day = c.synthetic_day
GROUP BY c.month_index, c.synthetic_day;


-- 3) Random Forest view: one row per day, target + engineered features.
--    Only information from PREVIOUS days is used as features (no leakage):
--    same-day counts like n_orders are NOT features, only their lags.
--    Early days have no 7/30-day history yet, so missing lags are filled with
--    the average of the history that does exist (COALESCE). This keeps month 1
--    (the only January before the validation period) in the training data.
--    Only day 1 has no history at all; the model script drops it.
CREATE OR REPLACE VIEW v_rf_features AS
SELECT
    month_index,
    synthetic_day,
    day_index,
    year,
    month_num,
    quarter_num,
    net_sales                                                   AS target_net_sales,

    -- calendar features
    CASE WHEN synthetic_day <= 5  THEN 1 ELSE 0 END             AS is_month_start,
    CASE WHEN synthetic_day >= 26 THEN 1 ELSE 0 END             AS is_month_end,

    -- lag features (previous days' sales)
    LAG(net_sales, 1)  OVER w                                   AS sales_lag_1,
    COALESCE(LAG(net_sales, 7) OVER w,
             AVG(net_sales) OVER (ORDER BY day_index ROWS BETWEEN 7 PRECEDING AND 1 PRECEDING))
                                                                AS sales_lag_7,
    COALESCE(LAG(net_sales, 30) OVER w,                                            -- same day last month
             AVG(net_sales) OVER (ORDER BY day_index ROWS BETWEEN 30 PRECEDING AND 1 PRECEDING))
                                                                AS sales_lag_30,

    -- rolling averages over previous days (current day excluded)
    AVG(net_sales) OVER (ORDER BY day_index ROWS BETWEEN 7  PRECEDING AND 1 PRECEDING) AS sales_roll_mean_7,
    AVG(net_sales) OVER (ORDER BY day_index ROWS BETWEEN 30 PRECEDING AND 1 PRECEDING) AS sales_roll_mean_30,
    COALESCE(STDDEV(net_sales) OVER (ORDER BY day_index ROWS BETWEEN 7 PRECEDING AND 1 PRECEDING), 0)
                                                                AS sales_roll_std_7,

    -- lagged activity features
    LAG(n_orders, 1)      OVER w                                AS orders_lag_1,
    AVG(n_orders) OVER (ORDER BY day_index ROWS BETWEEN 7 PRECEDING AND 1 PRECEDING) AS orders_roll_mean_7,
    LAG(returns_value, 1) OVER w                                AS returns_lag_1
FROM v_daily_sales
WINDOW w AS (ORDER BY day_index);


-- 4) Moving Average view: one row per MONTH (real monthly totals, no synthetic days needed).
CREATE OR REPLACE VIEW v_ma_monthly_sales AS
SELECT
    month_index,
    MIN(year)                AS year,
    MIN(month_num)           AS month_num,
    MIN(quarter_num)         AS quarter_num,
    SUM(net_sales)           AS net_sales,
    SUM(returns_value)       AS returns_value,
    SUM(n_orders)            AS n_orders
FROM v_daily_sales
GROUP BY month_index;


-- 5) Monthly business trend (EDA + dashboard): gross vs returns vs net, orders, customers.
CREATE OR REPLACE VIEW v_monthly_trend AS
SELECT
    o.month_index,
    o.year,
    o.month_num,
    SUM(oi.price_paid)                                              AS net_sales,
    SUM(CASE WHEN oi.price_paid > 0 THEN oi.price_paid ELSE 0 END)  AS gross_sales,
    SUM(CASE WHEN oi.price_paid < 0 THEN oi.price_paid ELSE 0 END)  AS returns_value,
    COUNT(DISTINCT o.order_id)                                      AS n_orders,
    COUNT(DISTINCT o.customer_id)                                   AS n_customers,
    SUM(oi.price_paid) / COUNT(DISTINCT o.order_id)                 AS avg_order_value
FROM orders o
JOIN order_items oi ON oi.order_id = o.order_id
GROUP BY o.month_index, o.year, o.month_num;


-- 6) Category performance: which categories drive sales and which have most returns.
CREATE OR REPLACE VIEW v_category_sales AS
SELECT
    c.category_name,
    SUM(oi.price_paid)                                              AS net_sales,
    SUM(CASE WHEN oi.price_paid > 0 THEN oi.price_paid ELSE 0 END)  AS gross_sales,
    SUM(CASE WHEN oi.price_paid < 0 THEN oi.price_paid ELSE 0 END)  AS returns_value,
    COUNT(DISTINCT oi.order_id)                                     AS n_orders,
    COUNT(DISTINCT p.item_number)                                   AS n_products
FROM order_items oi
JOIN products   p ON p.item_number = oi.item_number
JOIN categories c ON c.category_id = p.category_id
GROUP BY c.category_name;


-- 7) Product performance: best sellers by revenue and how often they are ordered.
CREATE OR REPLACE VIEW v_product_sales AS
SELECT
    p.item_number,
    p.product_name,
    c.category_name,
    SUM(oi.price_paid)              AS net_sales,
    SUM(oi.quantity)                AS net_quantity,
    COUNT(DISTINCT oi.order_id)     AS n_orders
FROM order_items oi
JOIN products   p ON p.item_number = oi.item_number
JOIN categories c ON c.category_id = p.category_id
GROUP BY p.item_number, p.product_name, c.category_name;


-- 8) Market Basket view: one row per (order, product) that was actually BOUGHT.
--    Negative lines are returns/adjustments, not purchases, so they are excluded.
CREATE OR REPLACE VIEW v_basket_items AS
SELECT DISTINCT
    oi.order_id,
    p.product_name,
    c.category_name
FROM order_items oi
JOIN products   p ON p.item_number = oi.item_number
JOIN categories c ON c.category_id = p.category_id
WHERE oi.price_paid > 0;


-- 9) Customer features for K-Means clustering: one row per customer.
CREATE OR REPLACE VIEW v_customer_features AS
SELECT
    cu.customer_id,
    cu.customer_name,
    SUM(oi.price_paid)                                              AS net_sales,
    SUM(CASE WHEN oi.price_paid > 0 THEN oi.price_paid ELSE 0 END)  AS gross_sales,
    -SUM(CASE WHEN oi.price_paid < 0 THEN oi.price_paid ELSE 0 END) AS returns_value,
    COUNT(DISTINCT o.order_id)                                      AS n_orders,
    COUNT(DISTINCT o.month_index)                                   AS active_months,
    COUNT(*)::NUMERIC / COUNT(DISTINCT o.order_id)                  AS lines_per_order,
    COUNT(DISTINCT oi.item_number)                                  AS n_products,
    COUNT(DISTINCT p.category_id)                                   AS n_categories,
    MAX(o.month_index)                                              AS last_active_month
FROM customers cu
JOIN orders      o  ON o.customer_id = cu.customer_id
JOIN order_items oi ON oi.order_id   = o.order_id
JOIN products    p  ON p.item_number = oi.item_number
GROUP BY cu.customer_id, cu.customer_name;
