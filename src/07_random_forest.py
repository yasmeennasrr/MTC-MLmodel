"""
07_random_forest.py
-------------------
Random Forest Regression to forecast sales.

  * Data comes from the PostgreSQL view v_rf_features (one row per synthetic day).
  * The model learns DAILY net sales, but we only EVALUATE on monthly
    totals (daily predictions are summed up), because that is the business question.
  * Headline performance = monthly accuracy = 100% - MAPE (mean absolute % error of the
    test months). Absolute errors are used so over- and under-forecasts cannot cancel out.

Time splits (month_index 1..24):
  Fold 1: train  1-12  | validate 13-15
  Fold 2: train  1-15  | validate 16-18
  Fold 3: train  1-18  | validate 19-21
  Test  : train  1-21  | test     22-24   (touched only once, at the end)

Only day 1 is dropped (it has no previous day at all). For the rest of month 1 the
view fills missing lags with the average of the history so far, so January 2024
(the only January before validation) stays in the training data.

Overfitting rule (one-sided): (test RMSE - mean validation RMSE) / mean validation RMSE must be <= 5%.
  The test error may be at most 5% WORSE than the validation error. A test error that is lower than
  validation is not overfitting (it usually means the test quarter was easier), so it always passes.
"""

import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from sklearn.ensemble import RandomForestRegressor
from sklearn.metrics import mean_squared_error, r2_score
from sklearn.model_selection import ParameterGrid

import plot_style as ps
from db_config import get_engine

ps.apply()

ROOT = Path(__file__).resolve().parents[1]
RESULTS_DIR = ROOT / "outputs" / "model_results"
FIG_DIR = ROOT / "outputs" / "figures"
RANDOM_STATE = 42
OVERFIT_LIMIT = 0.05

TARGET = "target_net_sales"
FEATURES = [
    "synthetic_day", "month_num", "quarter_num", "is_month_start", "is_month_end",
    "sales_lag_1", "sales_lag_7", "sales_lag_30",
    "sales_roll_mean_7", "sales_roll_mean_30", "sales_roll_std_7",
    "orders_lag_1", "orders_roll_mean_7", "returns_lag_1",
]

FOLDS = [  # (last training month, validation months)
    (12, [13, 14, 15]),
    (15, [16, 17, 18]),
    (18, [19, 20, 21]),
]
TEST_MONTHS = [22, 23, 24]

PARAM_GRID = {
    "n_estimators":     [100, 300],                     # more trees = more stable, slower
    "max_depth":        [5, 10, None],                  # limits how complex each tree gets
    "min_samples_leaf": [1, 5, 10],                     # bigger leaves = smoother, less overfitting
    "max_features":     ["sqrt", 0.5, 1.0],             # features tried per split (randomness)
    "criterion":        ["squared_error", "absolute_error"],  # MSE vs MAE split rule
}


def load_data():
    df = pd.read_sql("SELECT * FROM v_rf_features ORDER BY day_index", get_engine())
    df = df.dropna(subset=FEATURES).reset_index(drop=True)   # drops day 1 only
    return df


def monthly_totals(df_part, daily_pred):
    """Sum actual and predicted daily sales up to month level."""
    out = df_part[["month_index", TARGET]].copy()
    out["predicted"] = daily_pred
    return out.groupby("month_index").agg(actual=(TARGET, "sum"), predicted=("predicted", "sum"))


def rmse(a, b):
    return float(np.sqrt(mean_squared_error(a, b)))


def mape(actual, predicted):
    """Mean absolute % error over the months. Each month's miss counts in full, so over- and
    under-forecasts cannot cancel out (unlike a quarter-total error)."""
    actual, predicted = np.asarray(actual, float), np.asarray(predicted, float)
    return float(np.mean(np.abs(predicted - actual) / np.abs(actual)) * 100)


def fit_predict(params, train, other):
    model = RandomForestRegressor(**params, random_state=RANDOM_STATE, n_jobs=-1)
    model.fit(train[FEATURES], train[TARGET])
    return model, model.predict(other[FEATURES])


def grid_search(df):
    rows = []
    grid = list(ParameterGrid(PARAM_GRID))
    print(f"Grid search: {len(grid)} combinations x {len(FOLDS)} folds")
    for i, params in enumerate(grid, 1):
        fold_rmse, val_months = [], []
        for last_train, val_m in FOLDS:
            train = df[df.month_index <= last_train]
            val = df[df.month_index.isin(val_m)]
            _, pred = fit_predict(params, train, val)
            m = monthly_totals(val, pred)
            fold_rmse.append(rmse(m.actual, m.predicted))
            val_months.append(m)
        pooled = pd.concat(val_months)  # all 9 validation months together
        rows.append({**params,
                     "fold1_rmse": fold_rmse[0], "fold2_rmse": fold_rmse[1], "fold3_rmse": fold_rmse[2],
                     "mean_val_rmse": np.mean(fold_rmse),
                     "val_r2": r2_score(pooled.actual, pooled.predicted)})
        if i % 20 == 0:
            print(f"  {i}/{len(grid)} done")
    results = pd.DataFrame(rows).sort_values("mean_val_rmse").reset_index(drop=True)
    results["max_depth"] = results["max_depth"].astype(object)
    return results


def evaluate_on_test(df, params):
    train = df[df.month_index <= TEST_MONTHS[0] - 1]
    test = df[df.month_index.isin(TEST_MONTHS)]
    model, pred = fit_predict(params, train, test)
    monthly = monthly_totals(test, pred)
    test_mape = mape(monthly.actual, monthly.predicted)
    metrics = {
        "test_monthly_rmse": rmse(monthly.actual, monthly.predicted),
        "test_monthly_r2": float(r2_score(monthly.actual, monthly.predicted)),
        "test_monthly_mape": test_mape,
        "test_monthly_accuracy": 100 - test_mape,   # headline performance number
        "test_daily_rmse": rmse(test[TARGET], pred),
        "test_daily_r2": float(r2_score(test[TARGET], pred)),
    }
    return model, monthly, metrics


def plot_results(monthly, model):
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    ax = monthly[["actual", "predicted"]].plot(kind="bar", figsize=(7, 4), rot=0, color=[ps.INK, ps.GREEN])
    ax.yaxis.set_major_formatter(ps.thousands)
    ax.set_title("Random Forest - test months: actual vs predicted net sales")
    ax.set_xlabel("month_index"); ax.set_ylabel("Net sales")
    plt.tight_layout(); plt.savefig(FIG_DIR / "rf_test_actual_vs_predicted.png", dpi=150); plt.close()

    imp = pd.Series(model.feature_importances_, index=FEATURES).sort_values()
    ax = imp.plot(kind="barh", figsize=(7, 5), title="Random Forest - feature importance", color=ps.GREEN)
    ax.grid(axis="x"); ax.grid(axis="y", visible=False)
    plt.tight_layout(); plt.savefig(FIG_DIR / "rf_feature_importance.png", dpi=150); plt.close()
    return imp.sort_values(ascending=False)


def main():
    RESULTS_DIR.mkdir(parents=True, exist_ok=True)
    df = load_data()
    print(f"Rows used: {len(df)} days (months {df.month_index.min()}-{df.month_index.max()})")

    # 1) grid search on the 3 validation folds
    results = grid_search(df)
    results.to_csv(RESULTS_DIR / "rf_grid_search.csv", index=False)

    # squared_error vs absolute_error: best of each
    best_by_criterion = results.groupby("criterion").first()[["mean_val_rmse", "val_r2"]]
    print("\nBest validation RMSE per criterion:\n", best_by_criterion.round(1))

    best = results.iloc[0]
    best_params = {k: best[k] for k in PARAM_GRID}
    best_params["max_depth"] = None if pd.isna(best_params["max_depth"]) else int(best_params["max_depth"])
    best_params["n_estimators"] = int(best_params["n_estimators"])
    best_params["min_samples_leaf"] = int(best_params["min_samples_leaf"])
    print("\nBest parameters:", best_params)
    print(f"Mean validation monthly RMSE: {best.mean_val_rmse:,.0f} | validation R2: {best.val_r2:.3f}")

    # 2) final model: train on months 1-21, test once on 22-24
    model, monthly, metrics = evaluate_on_test(df, best_params)
    worse = (metrics["test_monthly_rmse"] - best.mean_val_rmse) / best.mean_val_rmse   # > 0: test is worse
    gap = abs(worse)
    metrics.update({"mean_val_rmse": float(best.mean_val_rmse), "val_r2": float(best.val_r2),
                    "val_test_gap_pct": float(gap * 100), "test_minus_val_pct": float(worse * 100),
                    "overfitting": bool(worse > OVERFIT_LIMIT),
                    "best_params": best_params})

    print("\nTest months (actual vs predicted):\n", monthly.round(0))
    print(f"Test monthly RMSE: {metrics['test_monthly_rmse']:,.0f} | R2: {metrics['test_monthly_r2']:.3f}")
    print(f"Test monthly MAPE: {metrics['test_monthly_mape']:.1f}% -> "
          f"monthly accuracy {metrics['test_monthly_accuracy']:.1f}%")
    print(f"Test RMSE vs validation RMSE: {worse*100:+.1f}% -> "
          f"{'OVERFITTING (test more than 5% worse)' if worse > OVERFIT_LIMIT else 'OK (test at most 5% worse)'}")

    imp = plot_results(monthly, model)
    print("\nTop features:\n", imp.head(5).round(3))

    monthly.to_csv(RESULTS_DIR / "rf_test_monthly_predictions.csv")
    (RESULTS_DIR / "rf_summary.json").write_text(json.dumps(metrics, indent=2))
    print(f"\nSaved results to {RESULTS_DIR.relative_to(ROOT)} and figures to {FIG_DIR.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
