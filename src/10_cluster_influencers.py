"""
10_cluster_influencers.py
-------------------------
Which features shape each customer segment, and how the segments link to the market basket rules.

Runs on saved outputs (no database needed):
  outputs/tables/cluster_assignments.csv       one row per customer: 7 features + cluster
  outputs/tables/mba_bundle_opportunities.csv  new bundle ideas (from 09_bundle_opportunities.py)

Steps
  1. Prepare the 7 features exactly as 06_clustering_pca.py (signed log / log1p + StandardScaler)
     and refit K-Means to check the saved clusters are reproduced.
  2. Feature RANK per cluster: the cluster's average of each scaled feature is a z-score
     (how many standard deviations the cluster sits above or below all customers).
     Features are ranked by |z| inside each cluster. ANOVA F ranks them across all clusters.
  3. INFLUENCERS: K-Means has no feature importance of its own, so we train a surrogate
     Random Forest classifier that predicts the cluster from the 7 features (5-fold CV accuracy
     shows it copies K-Means well) and explain it with SHAP:
       main influencers           = mean |SHAP| over all customers and clusters
       cluster-specific influencers = mean SHAP towards cluster c, for the customers of c
     Permutation importance is a second, model-agnostic check of the main ranking.
  4. LINK TO MARKET BASKET: share of orders and order lines per segment (whose baskets the rules
     describe), product range per segment, and which bundle ideas fit which segment.
  5. Optional: if the PostgreSQL database is reachable, Apriori is rerun per segment
     (outputs/tables/mba_rules_by_segment.csv). Without it, this step is skipped.

Outputs: outputs/tables/cluster_*.csv, outputs/figures/cluster_*.png
"""

import warnings
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import shap
from mlxtend.frequent_patterns import apriori, association_rules
from sqlalchemy.exc import OperationalError
from sklearn.cluster import KMeans
from sklearn.ensemble import RandomForestClassifier
from sklearn.feature_selection import f_classif
from sklearn.inspection import permutation_importance
from sklearn.metrics import adjusted_rand_score
from sklearn.model_selection import StratifiedKFold, cross_val_score
from sklearn.preprocessing import StandardScaler

import plot_style as ps
from db_config import get_engine

ps.apply()
warnings.filterwarnings("ignore", category=RuntimeWarning)
warnings.filterwarnings("ignore", category=UserWarning)

ROOT = Path(__file__).resolve().parents[1]
TAB_DIR = ROOT / "outputs" / "tables"
FIG_DIR = ROOT / "outputs" / "figures"
RANDOM_STATE = 42
FEATURES = ["net_sales", "return_share", "n_orders", "active_months",
            "lines_per_order", "n_products", "n_categories"]
SEGMENTS = ["Return/credit-only accounts", "Occasional small buyers",
            "Regular mid-size customers", "Key accounts"]
SEG_COLORS = [ps.CORAL, ps.MUSTARD, ps.GREEN_LIGHT, ps.GREEN]
MIN_SUPPORT_SEGMENT = 0.05


def prepare(df):
    """Same transforms as 06_clustering_pca.py."""
    X = df[FEATURES].astype(float).copy()
    X["net_sales"] = np.sign(X.net_sales) * np.log1p(X.net_sales.abs())
    for c in ["n_orders", "active_months", "lines_per_order", "n_products", "n_categories"]:
        X[c] = np.log1p(X[c])
    return pd.DataFrame(StandardScaler().fit_transform(X), columns=FEATURES, index=df.index)


def check_reproduced(X, labels):
    km = KMeans(n_clusters=4, n_init=10, random_state=RANDOM_STATE).fit(X)
    ari = adjusted_rand_score(labels, km.labels_)
    print(f"K-Means refit vs saved clusters: adjusted Rand index = {ari:.3f} (1 = identical)")
    return ari


def compare_k3_k4(X, df):
    """Where each of the 4 segments ends up if K-Means is run with k = 3 instead."""
    k3 = KMeans(n_clusters=3, n_init=10, random_state=RANDOM_STATE).fit_predict(X)
    counts = pd.crosstab(df.segment, k3)
    main_segment = counts.idxmax(axis=0)
    counts.columns = [f"k3_group_of_{main_segment[c]}" for c in counts.columns]
    counts.insert(0, "customers", counts.sum(axis=1))
    return counts.reindex(SEGMENTS[::-1])


def feature_ranks(X, labels):
    z = X.groupby(labels).mean()
    z.index = [SEGMENTS[i] for i in z.index]
    ranks = []
    for seg, row in z.iterrows():
        order = row.abs().sort_values(ascending=False)
        for r, f in enumerate(order.index, 1):
            ranks.append({"segment": seg, "rank": r, "feature": f, "z_score": row[f],
                          "direction": "above average" if row[f] > 0 else "below average"})
    ranks = pd.DataFrame(ranks)
    F, p = f_classif(X, labels)
    anova = (pd.DataFrame({"feature": FEATURES, "anova_F": F, "p_value": p})
             .sort_values("anova_F", ascending=False).reset_index(drop=True))
    anova["rank"] = range(1, len(anova) + 1)
    return z, ranks, anova


def surrogate_and_shap(X, labels):
    rf = RandomForestClassifier(n_estimators=300, max_depth=6, random_state=RANDOM_STATE, n_jobs=-1)
    cv = StratifiedKFold(5, shuffle=True, random_state=RANDOM_STATE)
    acc = cross_val_score(rf, X, labels, cv=cv, scoring="accuracy")
    print(f"Surrogate Random Forest, 5-fold CV accuracy: {acc.mean():.3f} (± {acc.std():.3f})")
    rf.fit(X, labels)

    sv = shap.TreeExplainer(rf).shap_values(X)        # (customers, features, clusters)
    sv = np.asarray(sv)
    if sv.shape[0] == len(rf.classes_) and sv.ndim == 3 and sv.shape[1] == len(X):
        sv = np.transpose(sv, (1, 2, 0))
    main = (pd.DataFrame({"feature": FEATURES, "mean_abs_shap": np.abs(sv).mean(axis=(0, 2))})
            .sort_values("mean_abs_shap", ascending=False).reset_index(drop=True))
    main["share_%"] = main.mean_abs_shap / main.mean_abs_shap.sum() * 100
    main["rank"] = range(1, len(main) + 1)

    perm = permutation_importance(rf, X, labels, n_repeats=20, random_state=RANDOM_STATE, n_jobs=-1)
    main["permutation_importance"] = main.feature.map(dict(zip(FEATURES, perm.importances_mean)))

    rows = []
    for ci, c in enumerate(rf.classes_):
        members = labels == c
        contrib = sv[members, :, ci].mean(axis=0)      # signed push towards this cluster
        strength = np.abs(sv[members, :, ci]).mean(axis=0)
        order = np.argsort(-strength)
        for r, j in enumerate(order, 1):
            rows.append({"segment": SEGMENTS[c], "rank": r, "feature": FEATURES[j],
                         "mean_abs_shap": strength[j], "mean_shap": contrib[j]})
    specific = pd.DataFrame(rows)
    specific["share_%"] = specific.groupby("segment").mean_abs_shap.transform(lambda s: s / s.sum() * 100)
    return acc, main, specific, rf


def basket_link(df, opps):
    """Whose baskets do the rules describe, and which bundle ideas fit each segment."""
    d = df.copy()
    d["orders"] = d.n_orders
    d["order_lines"] = d.n_orders * d.lines_per_order
    seg = d.groupby("segment").agg(customers=("customer_id", "count"), orders=("orders", "sum"),
                                   order_lines=("order_lines", "sum"),
                                   median_products=("n_products", "median"),
                                   median_categories=("n_categories", "median"),
                                   median_lines_per_order=("lines_per_order", "median"),
                                   share_3plus_categories=("n_categories", lambda s: (s >= 3).mean() * 100))
    seg["share_of_orders_%"] = seg.orders / seg.orders.sum() * 100
    seg["share_of_lines_%"] = seg.order_lines / seg.order_lines.sum() * 100
    seg = seg.reindex(SEGMENTS[::-1])

    new = opps[~opps.already_sold].copy()
    new["n_categories_in_bundle"] = new.categories.str.count(r" \+ ") + 1
    new["n_lines_in_bundle"] = new.lines.str.count(r" \+ ") + 1
    fit = {
        "Key accounts": "Cross-category bundles of 2-3 lines (adult care, family care, mother & baby); "
                        "their wide baskets create these rules. Use them as the first test accounts.",
        "Regular mid-size customers": "Range-widening bundles: add the missing line to what they already buy "
                                      "(adult care, paper). Most cross-sell gaps sit here.",
        "Occasional small buyers": "Small starter bundles from one need (paper bundle, baby changing) to raise "
                                   "basket size and order frequency.",
        "Return/credit-only accounts": "No bundle campaign. Clean the accounts first.",
    }
    seg["bundle_fit"] = seg.index.map(fit)
    return seg, new


def segment_rules():
    """Optional: Apriori per segment. Needs the database (v_basket_items + orders)."""
    try:
        items = pd.read_sql("SELECT b.order_id, o.customer_id, b.product_name "
                            "FROM v_basket_items b JOIN orders o ON o.order_id = b.order_id", get_engine())
    except OperationalError as e:
        print(f"Per-segment Apriori skipped (database not reachable: {type(e).__name__})")
        return None
    seg = pd.read_csv(TAB_DIR / "cluster_assignments.csv")[["customer_id", "segment"]]
    items = items.merge(seg, on="customer_id")
    return rules_by_segment(items)


def rules_by_segment(items):
    out = []
    for s, part in items.groupby("segment"):
        basket = pd.crosstab(part.order_id, part.product_name).astype(bool)
        if len(basket) < 50:
            continue
        freq = apriori(basket, min_support=MIN_SUPPORT_SEGMENT, use_colnames=True, max_len=2)
        if freq.empty:
            continue
        r = association_rules(freq, metric="confidence", min_threshold=0.5)
        r = r[r.lift >= 1.5]
        r["segment"], r["orders_in_segment"] = s, len(basket)
        r["if_bought"] = r.antecedents.apply(lambda a: " + ".join(sorted(a)))
        r["then_buys"] = r.consequents.apply(lambda a: " + ".join(sorted(a)))
        out.append(r[["segment", "orders_in_segment", "if_bought", "then_buys", "support", "confidence", "lift"]])
    res = pd.concat(out).sort_values(["segment", "lift"], ascending=[True, False]) if out else pd.DataFrame()
    if not res.empty:
        import importlib.util
        spec = importlib.util.spec_from_file_location("bo", Path(__file__).with_name("09_bundle_opportunities.py"))
        bo = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(bo)
        res["if_line"] = res.if_bought.map(bo.product_line)
        res["then_line"] = res.then_buys.map(bo.product_line)
        res["already_sold"] = res.if_line == res.then_line
    res.to_csv(TAB_DIR / "mba_rules_by_segment.csv", index=False)
    print(f"Per-segment rules saved: {len(res)}")
    summary = pd.DataFrame({"segment": SEGMENTS[::-1]})
    orders = items.groupby("segment").order_id.nunique()
    summary["orders"] = summary.segment.map(orders).fillna(0).astype(int)
    for col, mask in [("rules", None), ("same_line_rules", True), ("new_line_rules", False)]:
        cnt = (res if mask is None else res[res.already_sold == mask]).groupby("segment").size() if not res.empty else {}
        summary[col] = summary.segment.map(cnt).fillna(0).astype(int)
    summary.to_csv(TAB_DIR / "mba_rules_by_segment_summary.csv", index=False)
    print(summary.to_string(index=False))
    return res


def level(zv):
    """Label a cluster's z-score: within ±0.25 SD counts as average."""
    return "avg" if abs(zv) < 0.25 else "high" if zv > 0 else "low"


def plots(z, main, specific):
    """z: centroids in z-scores, used to label each feature as high or low in the segment."""
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    zz = z.loc[SEGMENTS[::-1], main.feature]
    fig, ax = plt.subplots(figsize=(8, 3.4))
    im = ax.imshow(zz.values, cmap="PuOr_r", vmin=-2, vmax=2, aspect="auto")
    ax.set_xticks(range(len(zz.columns)), zz.columns, rotation=30, ha="right")
    ax.set_yticks(range(len(zz.index)), zz.index)
    for i in range(zz.shape[0]):
        for j in range(zz.shape[1]):
            ax.text(j, i, f"{zz.iat[i, j]:+.1f}", ha="center", va="center", fontsize=9, color=ps.INK)
    ax.grid(False)
    fig.colorbar(im, ax=ax, label="z-score vs all customers")
    ax.set_title("Feature profile of each segment (columns ordered by overall influence)")
    plt.tight_layout(); plt.savefig(FIG_DIR / "cluster_feature_heatmap.png", dpi=150); plt.close()

    m = main.iloc[::-1]
    plt.figure(figsize=(7, 3.6))
    plt.barh(m.feature, m["share_%"], color=ps.GREEN)
    for y, v in enumerate(m["share_%"]):
        plt.text(v + 0.4, y, f"{v:.0f}%", va="center", fontsize=9, color=ps.MUTED)
    plt.grid(axis="x"); plt.grid(axis="y", visible=False)
    plt.xlabel("Share of mean |SHAP| (all segments)")
    plt.title("Main influencers: which features decide the segment")
    plt.tight_layout(); plt.savefig(FIG_DIR / "cluster_influencers_main.png", dpi=150); plt.close()

    fig, axes = plt.subplots(1, 4, figsize=(13, 3.8), sharex=False)
    for ax, seg, col in zip(axes, SEGMENTS[::-1], SEG_COLORS[::-1]):
        s = specific[specific.segment == seg].sort_values("mean_abs_shap")
        colors = [col if v > 0 else ps.GREY for v in s.mean_shap]
        names = [f"{f} ({level(z.loc[seg, f])})" for f in s.feature]
        ax.barh(names, s.mean_shap, color=colors)
        ax.axvline(0, color=ps.MUTED, lw=0.8)
        ax.set_title(seg, fontsize=10)
        ax.grid(axis="x"); ax.grid(axis="y", visible=False)
        ax.tick_params(axis="y", labelsize=8)
    fig.suptitle("Cluster-specific influencers: push towards each segment (mean SHAP; high/low/avg = segment vs all customers)",
                 fontsize=11)
    plt.tight_layout(); plt.savefig(FIG_DIR / "cluster_influencers_by_segment.png", dpi=150); plt.close()


def main():
    df = pd.read_csv(TAB_DIR / "cluster_assignments.csv")
    X = prepare(df)
    labels = df.cluster.values
    ari = check_reproduced(X, labels)

    k3 = compare_k3_k4(X, df)
    k3.to_csv(TAB_DIR / "cluster_k3_vs_k4.csv")
    print("\nSegments (k = 4) and where they go with k = 3:\n", k3.to_string())

    z, ranks, anova = feature_ranks(X, labels)
    acc, main_inf, specific, _ = surrogate_and_shap(X, labels)
    seg_link, new_bundles = basket_link(df, pd.read_csv(TAB_DIR / "mba_bundle_opportunities.csv"))

    z.to_csv(TAB_DIR / "cluster_feature_zscores.csv")
    ranks.to_csv(TAB_DIR / "cluster_feature_ranks.csv", index=False)
    anova.to_csv(TAB_DIR / "cluster_feature_anova.csv", index=False)
    main_inf.to_csv(TAB_DIR / "cluster_influencers_main.csv", index=False)
    specific.to_csv(TAB_DIR / "cluster_influencers_by_segment.csv", index=False)
    seg_link.to_csv(TAB_DIR / "cluster_basket_link.csv")
    pd.DataFrame([{"kmeans_refit_ari": ari, "surrogate_cv_accuracy": acc.mean(),
                   "surrogate_cv_std": acc.std()}]).to_csv(TAB_DIR / "cluster_influencer_checks.csv", index=False)

    print("\nCentroids (z-scores):\n", z.round(2).to_string())
    print("\nANOVA F ranking:\n", anova.round(1).to_string(index=False))
    print("\nMain influencers (SHAP):\n", main_inf.round(3).to_string(index=False))
    print("\nTop 3 influencers per segment:\n",
          specific[specific["rank"] <= 3].round(3).to_string(index=False))
    print("\nSegments and baskets:\n", seg_link.drop(columns="bundle_fit").round(1).to_string())

    plots(z, main_inf, specific)
    segment_rules()


if __name__ == "__main__":
    main()
