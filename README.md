# MTC Business Analytics Project

End-to-end analytics pipeline on the 2024–2025 order-items dataset
(158,619 transaction lines · 10,457 orders · 1,052 customers · 777 products · 26 categories · 24 months).

Raw Excel → cleaned CSV → PostgreSQL tables → SQL views → Python models → outputs.

## Project structure

```
Order_Items_2024_2025_Final Version.xlsx   raw data
requirements.txt
src/
  db_config.py               database connection settings (shared by all scripts)
  plot_style.py              shared chart colours and style for every figure
  01_prepare_data.py         clean data + create synthetic days
  02_create_database.sql     relational tables
  03_create_views.sql        reusable analysis views
  load_to_postgres.py        runs 02 + imports data + runs 03
  04_eda.py                  exploratory data analysis
  05_market_basket_analysis.py  Apriori rules + product recommendations
  06_clustering_pca.py       K-Means customer segments + PCA visualisation
  07_random_forest.py        Random Forest sales forecast
  08_moving_average.py       Moving Average forecast + comparison with Random Forest
  09_bundle_opportunities.py splits basket rules into bundles already sold vs new bundle ideas
  10_cluster_influencers.py  k = 3 vs k = 4 check, feature ranks per cluster, SHAP influencers, link to basket rules
                             (+ Apriori per segment when the database is available)
  11_rf_seed_check.py        refits the chosen Random Forest with 20 seeds (robustness check)
data/processed/              cleaned CSV (generated)
outputs/
  figures/                   charts (generated)
  tables/                    EDA, market basket and clustering tables (generated)
  model_results/             forecasting results and metrics (generated)
report/
  Analysis_Report.docx       detailed analysis report (models, features, testing, tuning, recommendations)
  build_report.py            rebuilds the report from outputs/
  figures/                   copies of the figures used in the report
presentation/
  Final_Presentation.pptx    22-slide deck with speaker notes
  update_slides.py           adds the model-detail slides to the original 13-slide deck
  figures/                   copies of the figures used in the slides
dashboard/                   Power BI file (to be added)
```

## How to run

1. Install and start PostgreSQL (e.g. Postgres.app on Mac, port 5432).
2. Install the Python packages and run the scripts in order:

```bash
pip install -r requirements.txt
python3 src/01_prepare_data.py
python3 src/load_to_postgres.py
python3 src/04_eda.py
python3 src/05_market_basket_analysis.py
python3 src/06_clustering_pca.py
python3 src/07_random_forest.py
python3 src/08_moving_average.py
python3 src/09_bundle_opportunities.py
python3 src/10_cluster_influencers.py
python3 src/11_rf_seed_check.py
python3 report/build_report.py
```

Connection defaults: `localhost:5432`, user = your OS username, database `mtc_project`.
To change them, set `PGHOST`, `PGPORT`, `PGUSER`, `PGPASSWORD` or `PGDATABASE`.

## Step by step

### 1. Data preparation — `01_prepare_data.py`
- Trims text fields and removes duplicate transaction IDs.
- Rebuilds the 82 missing unit prices as `Price Paid / Quantity`.
- **Keeps negative lines** (21,158 lines, about 13%). They are returns and adjustments, so all
  sales figures are **net sales**, the money the business actually keeps.
- Adds `month_index` (1 = Jan 2024 … 24 = Dec 2025).
- **Synthetic day:** the dataset has no day of month, so each **order** (not each transaction)
  gets a day from 1 to 30. Every month uses the same fixed, non-uniform weight pattern: busier on
  days 1–5 and 26–30, plus a mild weekly rhythm. Each month is drawn with its own random seed,
  so months follow the same rule without being copies. Seeds are fixed, so results are reproducible.

### 2. Database — `02_create_database.sql`
Normalised tables:

```
customers 1──* orders 1──* order_items *──1 products *──1 categories
```

`synthetic_day` is stored on `orders`, so all lines of an order share the same day.

### 3. Views — `03_create_views.sql`
| View | Grain | Purpose |
|---|---|---|
| `v_order_totals` | 1 row per order | All transaction lines of an order summed: net sales, returns, quantity, line count |
| `v_daily_sales` | 1 row per day (24 × 30 = 720) | All orders of a day summed. A full calendar is generated so empty days show as 0 |
| `v_rf_features` | 1 row per day | Random Forest input: target and engineered features |
| `v_ma_monthly_sales` | 1 row per month (24) | Moving Average input: real monthly net sales, returns, orders |
| `v_monthly_trend` | 1 row per month | Time trends: gross sales, returns, net sales, orders, customers, average order value |
| `v_category_sales` | 1 row per category | Category performance and return rates |
| `v_product_sales` | 1 row per product | Best sellers by revenue and order frequency |
| `v_basket_items` | 1 row per (order, product) bought | Market basket input (returns excluded, since a return isn't a purchase) |
| `v_customer_features` | 1 row per customer | Clustering input: value, frequency, basket size, breadth, returns |

Each analysis area (time, categories, products, baskets, customers, forecasting) has its own view,
so every script and the Power BI dashboard read the same definitions from the database.

Features in `v_rf_features`. Only past information is used, so nothing from the predicted day leaks in:
- Calendar: `synthetic_day`, `month_num`, `quarter_num`, `is_month_start`, `is_month_end`
- Sales lags: `sales_lag_1`, `sales_lag_7`, `sales_lag_30` (same day last month)
- Rolling stats: 7- and 30-day mean, 7-day standard deviation
- Activity: previous day's orders, 7-day average orders, previous day's returns

Same-day counts (for example, today's number of orders) are deliberately **not** used, because they
are not known before the day happens. In the first month, missing lags are filled with the
average of the history available so far.

### 4. EDA — `04_eda.py`
Charts and tables on trends, categories, products, customers and orders.

| Finding | Number |
|---|---|
| Net sales 2025 vs 2024 | **−17.2%** (11.0M → 9.1M) |
| Returns as % of gross sales | 0.7% in 2024 → **4.0% in 2025** |
| Where the 2025 returns are | Baby Diapers: 351K of 380K, concentrated in **Sep–Dec 2025** |
| Peak month | January in both years |
| Top categories | Baby Diapers 28%, Adult Diapers 22%, Feminine Care 10% of net sales |
| Product concentration | Top 20 of 778 products = 39% of net sales |
| Customer concentration | Top 20% of customers = **90%** of net sales |
| Typical order | Median 7 lines, median value 493 |

### 5. Market Basket Analysis — `05_market_basket_analysis.py`
- **Basket** = one order, **item** = one product. Only purchased lines are used (7,846 orders).
- Apriori with **min support 5%** (≈390 orders), itemsets up to 3 products.
  Products in fewer orders can't produce reliable rules.
- Rules kept if **confidence ≥ 50%** and **lift ≥ 1.5**: 1,589 rules, 289 of them cross-category.
- Metrics: *support* = share of orders with the itemset; *confidence* = P(then | if);
  *lift* = how many times more often than chance they're bought together.

**What we found**
- The strongest pair: LadySoft Maxi + LadySoft Maxi With Wings are in **26.5%** of all orders.
  90% of orders with the Maxi also contain the With Wings version.
- The highest-lift rules (lift 10–12) are **different sizes of the same line** (Velvet Comfort sizes 4↔5↔6,
  Darlings cotton buds 100↔200). Stores stock the full size range together.
- **Cross-category bundles:**
  - Adult Diapers (Active Shorts) + Under Pads → Darlings Jump-In baby diapers (72% confidence, lift 6.6), and the reverse.
    This looks like a care/hygiene bundle.
  - Facial Tissue → Hand Towels (52–88% confidence, lift ~5): a paper products bundle.

**Recommendation:** `recommend(basket)` uses rules whose "if" products are all in the basket and that
predict a single product, ranked by confidence. Example output for the 10 most popular products is in
`outputs/tables/mba_recommendations.csv`.

### 6. Clustering + PCA — `06_clustering_pca.py`
- **Customers** are clustered on 7 features: net sales, return share, orders, active months,
  lines per order, distinct products, distinct categories.
- Skewed features are log-transformed (signed log for net sales, which can be negative), then standardised.
- **k = 4.** The silhouette score is highest at k = 2–3 (0.48 / 0.47 vs 0.42), but k = 2 only splits
  buyers from non-buyers, and k = 3 mixes small occasional buyers with steady mid-size customers.
  The elbow bends around 3–4.

| Segment | Customers | Median orders | Median products | Share of net sales |
|---|---|---|---|---|
| Key accounts | 270 (26%) | 22 (active 22 of 24 months) | 128 across 14 categories | **72%** |
| Regular mid-size customers | 230 (22%) | 13 | 20 | 26% |
| Occasional small buyers | 171 (16%) | 3 | 4 | 2% |
| Return/credit-only accounts | 381 (36%) | 3 | 7 | −0.1% (only returns/credits) |

- **PCA** (only for the chart): PC1 = 72% of variance (overall customer size/activity),
  PC2 = 15% (mainly separates return-heavy accounts). Together they explain 87%.
- **Interpretation:** a quarter of customers drive almost three quarters of revenue. More than a third of
  customer accounts only have returns or credits and no purchases. That needs explaining by the business
  (credit notes, account mapping, or genuine returns).

### 7. Random Forest — `07_random_forest.py`
**Target:** daily net sales. The model trains on days, but it is **evaluated only on monthly and
quarterly totals** (daily predictions summed), because that is the business question.

**Time-based validation (expanding window):**

| | Train months | Evaluate months |
|---|---|---|
| Fold 1 | 1–12 | 13–15 |
| Fold 2 | 1–15 | 16–18 |
| Fold 3 | 1–18 | 19–21 |
| **Test** | 1–21 | **22–24** (used once, at the end) |

**Grid search:** 108 combinations × 3 folds, ranked by mean monthly RMSE.

| Hyperparameter | Values tried | Why |
|---|---|---|
| `n_estimators` | 100, 300 | More trees = more stable predictions |
| `max_depth` | 5, 10, None | Limits tree complexity (main overfitting control) |
| `min_samples_leaf` | 1, 5, 10 | Bigger leaves = smoother predictions |
| `max_features` | sqrt, 0.5, 1.0 | Randomness between trees |
| `criterion` | squared_error, absolute_error | MSE vs MAE split rule |

**Overfitting rule:** `|test RMSE − mean validation RMSE| / mean validation RMSE ≤ 5%`.

#### Results
Best model: `criterion=absolute_error, max_depth=5, min_samples_leaf=5, max_features=sqrt, n_estimators=100`

| Metric | Value |
|---|---|
| Mean validation RMSE (monthly) | 94,318 |
| Validation R² (9 monthly points) | 0.76 |
| Test RMSE (monthly) | 94,348 |
| Validation vs test gap | 0.03% → **no overfitting** |
| Q4 2025 total: actual vs predicted | 1,872,823 vs 1,878,276 (**+0.3%**) |

**Squared vs absolute error:** `absolute_error` won clearly (best validation RMSE 94K vs 151K).
Daily sales have large spikes and negative days caused by returns. Squared error lets a few
extreme days pull the splits around, while absolute error splits on the median and is more robust.

**Interpretation and limitations**
- The quarterly total is very accurate (+0.3%), but the split across months is weaker (test R² 0.33).
  The model over-predicts December 2025 (597K predicted vs 462K actual), a drop it had no signal for.
- The most important features are the 30-day rolling mean and the month, so recent sales level and
  seasonality (January peaks) drive the forecast.
- The days inside a month are synthetic, so day-level patterns are not real business behaviour.
  That is why we only report monthly and quarterly accuracy.
- Lag features use actual past daily sales (one-step-ahead). This is a realistic setup only if
  daily sales are recorded as they happen.
- Only 2 years of data means each calendar month has been seen at most twice.

Outputs: `outputs/model_results/rf_grid_search.csv`, `rf_test_monthly_predictions.csv`,
`rf_summary.json`, plus `outputs/figures/rf_test_actual_vs_predicted.png` and `rf_feature_importance.png`.

### 8. Moving Average — `08_moving_average.py`
**Forecast:** sales of month *t* = average actual sales of the previous *k* months. It works on
real monthly totals, so it doesn't need synthetic days. Like the RF, it is one-step-ahead
(actuals up to the previous month), so both models use the same information.

**Tuning:** the window *k* ∈ {1, 2, 3, 4, 6, 12} is chosen on the same 3 validation folds, then
tested once on months 22–24.

| k (months) | Mean validation RMSE |
|---|---|
| **12** | **171,425** |
| 6 | 183,010 |
| 4 | 197,612 |
| 2 | 205,714 |
| 3 | 207,112 |
| 1 | 224,326 |

Short windows fail badly on fold 1: after a quiet December they cannot foresee the January peak.
A 12-month window smooths over seasonality, which works best but still lags behind changes.

## Model comparison

| Metric | Moving Average (k=12) | Random Forest |
|---|---|---|
| Mean validation RMSE (monthly) | 171,425 | **94,318** |
| Validation R² | 0.22 | **0.76** |
| Test RMSE (monthly) | 182,055 | **94,348** |
| Test R² (3 months) | −1.51 | **0.33** |
| Q4 2025 total error | +23.1% | **+0.3%** |
| Validation vs test gap | 6.2% (rule not applied) | **0.03%** ✅ (5% rule) |

**Random Forest is the better model.** Its error is about half the Moving Average's, and its
quarterly forecast is almost exact. Why:
- **Seasonality:** the RF has `month_num` and knows January is a peak. The MA only averages the
  past, so it can't anticipate a spike or a dip.
- **Trend:** 2025 net sales were about 17% below 2024. The 12-month MA keeps averaging in the higher
  2024 months, so it over-forecasts every test month (Q4 +23%). The RF's 7- and 30-day rolling
  features react to the recent sales level much faster.
- **More information:** the RF combines recent levels, volatility, order activity and returns.
  The MA has a single number.

**About the MA's 6.2% gap:** the 5% overfitting rule applies only to the Random Forest. The MA
has a single setting (*k*), so it can't really overfit. Its gap comes from the downward trend:
the test quarter sits further from 2024 levels than the validation months did.

Outputs: `outputs/model_results/ma_window_search.csv`, `ma_test_monthly_predictions.csv`,
`ma_summary.json`, `model_comparison.csv`, and `outputs/figures/model_comparison_test.png`.

## Report and presentation

- **`report/Analysis_Report.docx`:** the written analysis (about two pages of text plus three figures):
  sales and returns, customer segments, bundles, the forecast, six recommendations and limitations.
- **`presentation/Final_Presentation.pptx`:** 13 slides for a 10-minute talk covering the pipeline,
  database design and views, a Power BI placeholder, the findings, the model results, recommendations
  and limitations. Speaker notes on each slide suggest a split: Yasmeen slides 1–5, Judy 6–9, Ann 10–13.

The figures in both come straight from `outputs/figures`, generated by scripts 04–08 in the
shared style from `src/plot_style.py`.
