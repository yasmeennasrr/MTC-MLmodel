"""
08_moving_average.py
--------------------
Moving Average forecast of MONTHLY net sales, compared with the Random Forest.

  forecast(month t) = average of the actual sales of the k previous months

  * Data comes from the PostgreSQL view v_ma_monthly_sales (one row per month).
  * One-step-ahead: each month uses actuals up to the month before. This is the same
    information the Random Forest had (actual daily sales up to the previous day).
  * The only setting is the window size k, tuned on the same 3 validation folds as the RF:
        Fold 1: validate 13-15 | Fold 2: validate 16-18 | Fold 3: validate 19-21
    and tested once on months 22-24.
  * The test-vs-validation change is reported for information only (the one-sided 5% overfitting rule
    applies to the RF).

Run 07_random_forest.py first: this script reads its saved results for the comparison.
"""

import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from sklearn.metrics import mean_squared_error, r2_score

import plot_style as ps
from db_config import get_engine

ps.apply()

ROOT = Path(__file__).resolve().parents[1]
RESULTS_DIR = ROOT / "outputs" / "model_results"
FIG_DIR = ROOT / "outputs" / "figures"

FOLDS = [[13, 14, 15], [16, 17, 18], [19, 20, 21]]
TEST_MONTHS = [22, 23, 24]
WINDOWS = [1, 2, 3, 4, 6, 12]   # months to average over


def rmse(a, b):
    return float(np.sqrt(mean_squared_error(a, b)))


def mape(actual, predicted):
    """Mean absolute % error over the months (errors cannot cancel out)."""
    actual, predicted = np.asarray(actual, float), np.asarray(predicted, float)
    return float(np.mean(np.abs(predicted - actual) / np.abs(actual)) * 100)


def load_data():
    df = pd.read_sql("SELECT month_index, net_sales FROM v_ma_monthly_sales ORDER BY month_index",
                     get_engine())
    return df.set_index("month_index")["net_sales"].astype(float)


def ma_forecast(sales, k):
    """Forecast for every month = mean of the k previous actual months (current excluded)."""
    return sales.shift(1).rolling(k).mean()


def tune_window(sales):
    rows = []
    for k in WINDOWS:
        fc = ma_forecast(sales, k)
        fold_rmse = [rmse(sales[m], fc[m]) for m in FOLDS]
        val_months = sum(FOLDS, [])
        rows.append({"window_k": k,
                     "fold1_rmse": fold_rmse[0], "fold2_rmse": fold_rmse[1], "fold3_rmse": fold_rmse[2],
                     "mean_val_rmse": np.mean(fold_rmse),
                     "val_r2": r2_score(sales[val_months], fc[val_months])})
    return pd.DataFrame(rows).sort_values("mean_val_rmse").reset_index(drop=True)


def main():
    sales = load_data()
    print(f"Months loaded: {len(sales)}")

    # 1) choose the window on the validation folds
    results = tune_window(sales)
    results.to_csv(RESULTS_DIR / "ma_window_search.csv", index=False)
    print("\nWindow search (validation, monthly RMSE):\n",
          results.round({"fold1_rmse": 0, "fold2_rmse": 0, "fold3_rmse": 0,
                         "mean_val_rmse": 0, "val_r2": 3}).to_string(index=False))
    best = results.iloc[0]
    k = int(best.window_k)

    # 2) test once on months 22-24
    fc = ma_forecast(sales, k)
    monthly = pd.DataFrame({"actual": sales[TEST_MONTHS], "predicted": fc[TEST_MONTHS]})
    test_rmse = rmse(monthly.actual, monthly.predicted)
    gap = abs(test_rmse - best.mean_val_rmse) / best.mean_val_rmse
    test_mape = mape(monthly.actual, monthly.predicted)
    metrics = {
        "best_window_k": k,
        "mean_val_rmse": float(best.mean_val_rmse), "val_r2": float(best.val_r2),
        "test_monthly_rmse": test_rmse,
        "test_monthly_r2": float(r2_score(monthly.actual, monthly.predicted)),
        "test_monthly_mape": test_mape, "test_monthly_accuracy": 100 - test_mape,
        "val_test_gap_pct": float(gap * 100),
        "test_minus_val_pct": float((test_rmse - best.mean_val_rmse) / best.mean_val_rmse * 100),
    }
    print(f"\nBest window: k = {k} months")
    print("Test months (actual vs predicted):\n", monthly.round(0))
    print(f"Test monthly RMSE: {test_rmse:,.0f} | validation RMSE: {best.mean_val_rmse:,.0f} "
          f"| gap {gap*100:.1f}%")
    print(f"Test monthly MAPE: {test_mape:.1f}% -> monthly accuracy {100 - test_mape:.1f}%")

    monthly.to_csv(RESULTS_DIR / "ma_test_monthly_predictions.csv")
    (RESULTS_DIR / "ma_summary.json").write_text(json.dumps(metrics, indent=2))

    # 3) compare with the Random Forest
    rf = json.loads((RESULTS_DIR / "rf_summary.json").read_text())
    rf_monthly = pd.read_csv(RESULTS_DIR / "rf_test_monthly_predictions.csv", index_col="month_index")
    keys = ["mean_val_rmse", "val_r2", "test_monthly_rmse", "test_monthly_r2",
            "test_monthly_mape", "test_monthly_accuracy", "val_test_gap_pct", "test_minus_val_pct"]
    comparison = pd.DataFrame({"Moving Average": [metrics[x] for x in keys],
                               "Random Forest": [rf[x] for x in keys]}, index=keys)
    comparison.to_csv(RESULTS_DIR / "model_comparison.csv")
    print("\nModel comparison:\n", comparison.round(3))

    FIG_DIR.mkdir(parents=True, exist_ok=True)
    plot = pd.DataFrame({"Actual": monthly.actual,
                         f"Moving Average (k={k})": monthly.predicted,
                         "Random Forest": rf_monthly.predicted})
    plot.index = ["Oct 2025", "Nov 2025", "Dec 2025"]
    ax = plot.plot(kind="bar", figsize=(7, 4.85), rot=0, color=[ps.INK, ps.GREY, ps.GREEN], width=0.75)
    for cont in ax.containers:
        ax.bar_label(cont, labels=[f"{v / 1000:.0f}K" for v in cont.datavalues], fontsize=9, color=ps.MUTED)
    ax.yaxis.set_major_formatter(ps.thousands)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.08), ncol=3)
    ax.set_title("Test months: actual vs Moving Average vs Random Forest")
    ax.set_xlabel(""); ax.set_ylabel("Net sales")
    plt.tight_layout(); plt.savefig(FIG_DIR / "model_comparison_test.png"); plt.close()

    print(f"\nSaved results to {RESULTS_DIR.relative_to(ROOT)} and figure to {FIG_DIR.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
