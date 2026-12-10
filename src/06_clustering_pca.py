"""
06_clustering_pca.py
--------------------
Customer segmentation with K-Means, visualised with PCA.

  Data: SQL view v_customer_features (one row per customer).

Features (7)
  net_sales, return_share, n_orders, active_months, lines_per_order, n_products, n_categories

Preparation
  * Sales and counts are very skewed -> log transform (signed log for net_sales,
    which can be negative when a customer returned more than they bought).
  * StandardScaler so every feature has the same weight in the distance.

Choosing k: elbow (inertia) + silhouette score for k = 2..8.
PCA: only for drawing the clusters in 2D; K-Means itself uses all 7 features.

Outputs: outputs/tables/cluster_*.csv, outputs/figures/cluster_*.png
"""

import warnings
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from sklearn.cluster import KMeans
from sklearn.decomposition import PCA
from sklearn.metrics import silhouette_score
from sklearn.preprocessing import StandardScaler

import plot_style as ps
from db_config import get_engine

ps.apply()

# numpy on macOS prints harmless "divide by zero in matmul" warnings; results are unaffected
warnings.filterwarnings("ignore", category=RuntimeWarning)

ROOT = Path(__file__).resolve().parents[1]
FIG_DIR = ROOT / "outputs" / "figures"
TAB_DIR = ROOT / "outputs" / "tables"
RANDOM_STATE = 42
K_RANGE = range(2, 9)

FEATURES = ["net_sales", "return_share", "n_orders", "active_months",
            "lines_per_order", "n_products", "n_categories"]


def load_customers():
    df = pd.read_sql("SELECT * FROM v_customer_features", get_engine())
    num = ["net_sales", "gross_sales", "returns_value", "lines_per_order"]
    df[num] = df[num].astype(float)
    # share of purchases that came back (0 if the customer never bought anything positive)
    df["return_share"] = np.where(df.gross_sales > 0, df.returns_value / df.gross_sales, 1.0)
    df["return_share"] = df["return_share"].clip(0, 1)
    return df


def prepare(df):
    X = df[FEATURES].copy()
    X["net_sales"] = np.sign(X.net_sales) * np.log1p(X.net_sales.abs())   # signed log
    for c in ["n_orders", "active_months", "lines_per_order", "n_products", "n_categories"]:
        X[c] = np.log1p(X[c])
    return StandardScaler().fit_transform(X)


def choose_k(X):
    rows = []
    for k in K_RANGE:
        km = KMeans(n_clusters=k, n_init=10, random_state=RANDOM_STATE).fit(X)
        rows.append({"k": k, "inertia": km.inertia_, "silhouette": silhouette_score(X, km.labels_)})
    scores = pd.DataFrame(rows)
    scores.to_csv(TAB_DIR / "cluster_k_selection.csv", index=False)

    fig, ax1 = plt.subplots(figsize=(7, 4))
    ax1.plot(scores.k, scores.inertia, marker="o", color=ps.GREEN, label="Inertia (elbow)")
    ax1.set_xlabel("k"); ax1.set_ylabel("Inertia")
    ax2 = ax1.twinx()
    ax2.plot(scores.k, scores.silhouette, marker="s", color=ps.CORAL, label="Silhouette")
    ax2.grid(False); ax2.spines["right"].set_visible(True)
    ax2.set_ylabel("Silhouette")
    fig.legend(loc="upper right"); plt.title("Choosing k: elbow and silhouette")
    plt.tight_layout(); plt.savefig(FIG_DIR / "cluster_k_selection.png", dpi=150); plt.close()
    print("k selection:\n", scores.round(3).to_string(index=False))
    return scores


def main():
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    TAB_DIR.mkdir(parents=True, exist_ok=True)
    df = load_customers()
    X = prepare(df)
    print(f"Customers: {len(df)} | features: {len(FEATURES)}")

    choose_k(X)
    # k = 4: silhouette is highest at 2-3, but k=2 only splits buyers vs non-buyers and
    # k=3 mixes small occasional buyers with steady mid-size customers. k=4 separates
    # them, the elbow bends around 3-4, and silhouette (0.42) is still reasonable.
    K = 4
    km = KMeans(n_clusters=K, n_init=10, random_state=RANDOM_STATE).fit(X)
    # rename clusters 0..3 by median net sales so names are stable and readable
    order = df.assign(c=km.labels_).groupby("c").net_sales.median().sort_values().index
    names = ["Return/credit-only accounts", "Occasional small buyers",
             "Regular mid-size customers", "Key accounts"]
    df["cluster"] = pd.Series(km.labels_).map({c: i for i, c in enumerate(order)})
    df["segment"] = df.cluster.map(dict(enumerate(names)))

    # cluster profiles in original units (medians are robust to the skew)
    profile = df.groupby(["cluster", "segment"]).agg(
        customers=("customer_id", "count"),
        total_net_sales=("net_sales", "sum"),
        median_net_sales=("net_sales", "median"),
        median_orders=("n_orders", "median"),
        median_active_months=("active_months", "median"),
        median_lines_per_order=("lines_per_order", "median"),
        median_products=("n_products", "median"),
        median_categories=("n_categories", "median"),
        mean_return_share=("return_share", "mean"),
    )
    profile["share_of_net_sales_%"] = profile.total_net_sales / df.net_sales.sum() * 100
    profile.to_csv(TAB_DIR / "cluster_profiles.csv")
    df[["customer_id", "customer_name", "cluster", "segment"] + FEATURES].to_csv(
        TAB_DIR / "cluster_assignments.csv", index=False)
    pd.set_option("display.width", 200)
    print(f"\nCluster profiles (k={K}):\n", profile.round(2).T.to_string())

    # PCA for the 2D picture
    pca = PCA(n_components=2, random_state=RANDOM_STATE)
    pcs = pca.fit_transform(X)
    var = pca.explained_variance_ratio_
    print(f"\nPCA: PC1 explains {var[0]:.1%}, PC2 {var[1]:.1%} (total {var.sum():.1%})")
    loadings = pd.DataFrame(pca.components_.T, index=FEATURES, columns=["PC1", "PC2"])
    loadings.to_csv(TAB_DIR / "cluster_pca_loadings.csv")
    print("PCA loadings:\n", loadings.round(2))

    plt.figure(figsize=(6.6, 4.85))
    for c in reversed(range(K)):
        m = df.cluster == c
        plt.scatter(pcs[m, 0], pcs[m, 1], s=10, alpha=0.75, color=ps.SEGMENT_COLORS[names[c]],
                    label=f"{names[c]} (n={m.sum()})")
    plt.grid(False)
    plt.xlabel(f"PC1 ({var[0]:.0%} of variance)"); plt.ylabel(f"PC2 ({var[1]:.0%} of variance)")
    plt.title("Customer clusters (K-Means) shown on 2 PCA components")
    plt.legend(fontsize=9, loc="upper left"); plt.tight_layout()
    plt.savefig(FIG_DIR / "cluster_pca_scatter.png", dpi=150); plt.close()
    print(f"\nSaved tables to {TAB_DIR.relative_to(ROOT)} and charts to {FIG_DIR.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
