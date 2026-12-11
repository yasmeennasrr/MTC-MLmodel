"""
11_rf_seed_check.py
-------------------
Robustness check for the Random Forest: how much do the scores depend on the random draws?

The chosen hyperparameters (outputs/model_results/rf_summary.json) are refitted with 20 different
random_state values on the same 3 validation folds and the same test quarter. A single run can be
lucky or unlucky; the spread over 20 runs shows what to expect.

Run 07_random_forest.py first. Needs the database (v_rf_features).
Output: outputs/model_results/rf_seed_check.csv
"""

import importlib.util
import json
from pathlib import Path

import numpy as np
import pandas as pd
from sklearn.ensemble import RandomForestRegressor

ROOT = Path(__file__).resolve().parents[1]
RESULTS_DIR = ROOT / "outputs" / "model_results"
N_SEEDS = 20

spec = importlib.util.spec_from_file_location("rf", Path(__file__).with_name("07_random_forest.py"))
rf = importlib.util.module_from_spec(spec)
spec.loader.exec_module(rf)


def main():
    df = rf.load_data()
    params = json.loads((RESULTS_DIR / "rf_summary.json").read_text())["best_params"]
    rows = []
    for seed in range(N_SEEDS):
        def fit_predict(train, other):
            m = RandomForestRegressor(**params, random_state=seed, n_jobs=-1)
            return m.fit(train[rf.FEATURES], train[rf.TARGET]).predict(other[rf.FEATURES])

        fold_rmse = []
        for last_train, val_m in rf.FOLDS:
            val = df[df.month_index.isin(val_m)]
            m = rf.monthly_totals(val, fit_predict(df[df.month_index <= last_train], val))
            fold_rmse.append(rf.rmse(m.actual, m.predicted))
        test = df[df.month_index.isin(rf.TEST_MONTHS)]
        m = rf.monthly_totals(test, fit_predict(df[df.month_index <= rf.TEST_MONTHS[0] - 1], test))
        val_rmse, test_rmse = float(np.mean(fold_rmse)), rf.rmse(m.actual, m.predicted)
        rows.append({"random_state": seed, "mean_val_rmse": val_rmse, "test_monthly_rmse": test_rmse,
                     "test_minus_val_pct": (test_rmse - val_rmse) / val_rmse * 100,
                     "gap_pct": abs(test_rmse - val_rmse) / val_rmse * 100,
                     "test_monthly_mape": rf.mape(m.actual, m.predicted),
                     "test_monthly_accuracy": 100 - rf.mape(m.actual, m.predicted)})
    res = pd.DataFrame(rows)
    res.to_csv(RESULTS_DIR / "rf_seed_check.csv", index=False)
    print(res.round(1).to_string(index=False))
    res["passes_one_sided_rule"] = res.test_minus_val_pct <= 5
    res.to_csv(RESULTS_DIR / "rf_seed_check.csv", index=False)
    print(f"\nPass one-sided rule (test at most 5% worse): {res.passes_one_sided_rule.sum()} of {N_SEEDS} | "
          f"absolute gap within 5%: {(res.gap_pct <= 5).sum()} of {N_SEEDS} seeds | "
          f"test better than validation: {(res.test_minus_val_pct < 0).sum()} of {N_SEEDS} | "
          f"monthly accuracy {res.test_monthly_accuracy.min():.1f}-{res.test_monthly_accuracy.max():.1f}%")


if __name__ == "__main__":
    main()
