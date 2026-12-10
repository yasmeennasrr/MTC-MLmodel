"""
05_market_basket_analysis.py
----------------------------
Market Basket Analysis (Apriori) + a simple recommender.

  basket = one order (order_id)        item = one product (product_name)
  Data: SQL view v_basket_items (only purchased lines; returns excluded).

Metrics
  support    = share of all baskets that contain the itemset
  confidence = P(B in basket | A in basket)
  lift       = confidence / support(B); > 1 means A and B are bought together
               more often than chance

Choices
  * MIN_SUPPORT = 5%: an itemset must appear in at least ~390 of 7,846 orders.
  * Rules kept if confidence >= 50% and lift >= 1.5, itemsets up to 3 products.

Outputs: outputs/tables/mba_*.csv, outputs/figures/mba_*.png
"""

from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from mlxtend.frequent_patterns import apriori, association_rules

import plot_style as ps
from db_config import get_engine

ps.apply()

ROOT = Path(__file__).resolve().parents[1]
FIG_DIR = ROOT / "outputs" / "figures"
TAB_DIR = ROOT / "outputs" / "tables"

MIN_SUPPORT = 0.05
MIN_CONFIDENCE = 0.5
MIN_LIFT = 1.5
MAX_LEN = 3


def load_baskets():
    items = pd.read_sql("SELECT order_id, product_name FROM v_basket_items", get_engine())
    # one row per order, one True/False column per product
    basket = pd.crosstab(items.order_id, items.product_name).astype(bool)
    print(f"Baskets: {basket.shape[0]:,} orders x {basket.shape[1]} products")
    return basket


def to_text(itemset):
    return " + ".join(sorted(itemset))


def find_rules(basket):
    frequent = apriori(basket, min_support=MIN_SUPPORT, use_colnames=True, max_len=MAX_LEN)
    frequent["size"] = frequent.itemsets.apply(len)
    print(f"Frequent itemsets (support >= {MIN_SUPPORT:.0%}): "
          f"{frequent['size'].value_counts().sort_index().to_dict()}  (size: count)")

    # frequent PAIRS table
    pairs = frequent[frequent["size"] == 2].sort_values("support", ascending=False).copy()
    pairs["pair"] = pairs.itemsets.apply(to_text)
    pairs[["pair", "support"]].to_csv(TAB_DIR / "mba_frequent_pairs.csv", index=False)

    rules = association_rules(frequent, metric="confidence", min_threshold=MIN_CONFIDENCE)
    rules = rules[rules.lift >= MIN_LIFT].sort_values(["lift", "confidence"], ascending=False)
    rules["if_bought"] = rules.antecedents.apply(to_text)
    rules["then_buys"] = rules.consequents.apply(to_text)
    cols = ["if_bought", "then_buys", "support", "confidence", "lift"]
    rules[cols].to_csv(TAB_DIR / "mba_association_rules.csv", index=False)
    print(f"Association rules (confidence >= {MIN_CONFIDENCE:.0%}, lift >= {MIN_LIFT}): {len(rules)}")
    return pairs, rules


def recommend(basket_items, rules, top_n=3):
    """Suggest products for a basket.
    Uses rules whose 'if' part is fully in the basket and that predict ONE product,
    ranked by confidence (= how likely the customer is to also buy it).
    All rules already have lift >= 1.5, so every suggestion is a real association."""
    basket_items = set(basket_items)
    single = rules[rules.consequents.apply(len) == 1]
    hits = single[single.antecedents.apply(lambda a: a <= basket_items)]
    hits = hits.sort_values(["confidence", "lift"], ascending=False)
    recs = []
    for _, r in hits.iterrows():
        product = next(iter(r.consequents))
        if product not in basket_items and product not in [x[0] for x in recs]:
            recs.append((product, r.confidence, r.lift))
    return recs[:top_n]


def cross_category_rules(rules):
    """Rules where the 'then' product is in a different category than every 'if' product:
    these are the cross-selling opportunities (not just other sizes of the same line)."""
    cats = pd.read_sql("SELECT DISTINCT product_name, category_name FROM v_basket_items", get_engine())
    cat_of = dict(zip(cats.product_name, cats.category_name))
    r = rules[rules.consequents.apply(len) == 1].copy()
    r["if_categories"] = r.antecedents.apply(lambda a: " + ".join(sorted({cat_of[p] for p in a})))
    r["then_category"] = r.consequents.apply(lambda c: cat_of[next(iter(c))])
    r = r[r.apply(lambda x: x.then_category not in x.if_categories, axis=1)]
    cols = ["if_bought", "if_categories", "then_buys", "then_category", "support", "confidence", "lift"]
    r[cols].to_csv(TAB_DIR / "mba_cross_category_rules.csv", index=False)
    return r[cols]


def recommendation_table(rules, products):
    rows = []
    for p in products:
        for rank, (rec, conf, lift) in enumerate(recommend([p], rules), 1):
            rows.append({"customer_buys": p, "rank": rank, "recommend": rec,
                         "confidence": round(conf, 3), "lift": round(lift, 2)})
    return pd.DataFrame(rows)


def plots(pairs, rules):
    top = pairs.head(10).iloc[::-1]
    plt.figure(figsize=(10, 5))
    plt.barh(top.pair.str.slice(0, 80), top.support, color=ps.GREEN)
    plt.grid(axis="x"); plt.grid(axis="y", visible=False)
    plt.title("Top 10 frequent product pairs (support)"); plt.xlabel("Support")
    plt.yticks(fontsize=6)
    plt.tight_layout(); plt.savefig(FIG_DIR / "mba_top_pairs.png", dpi=150); plt.close()

    plt.figure(figsize=(7, 5))
    sc = plt.scatter(rules.support, rules.confidence, c=rules.lift, cmap="YlGn", s=15, edgecolors=ps.GREY, linewidths=0.3)
    plt.colorbar(sc, label="Lift")
    plt.xlabel("Support"); plt.ylabel("Confidence")
    plt.title("Association rules: support vs confidence (colour = lift)")
    plt.tight_layout(); plt.savefig(FIG_DIR / "mba_rules_scatter.png", dpi=150); plt.close()


def main():
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    TAB_DIR.mkdir(parents=True, exist_ok=True)
    basket = load_baskets()
    pairs, rules = find_rules(basket)

    pd.set_option("display.max_colwidth", 55)
    print("\nTop 5 frequent pairs:\n", pairs[["pair", "support"]].head(5).round(3).to_string(index=False))
    print("\nTop 10 rules by lift:\n",
          rules[["if_bought", "then_buys", "support", "confidence", "lift"]].head(10).round(3).to_string(index=False))

    cross = cross_category_rules(rules)
    print(f"\nCross-category rules: {len(cross)} of {len(rules)}. Top 8 by lift:\n",
          cross[["if_bought", "then_buys", "then_category", "confidence", "lift"]]
          .head(8).round(3).to_string(index=False))

    # recommendations for the 10 most frequently bought products
    popular = basket.sum().sort_values(ascending=False).head(10).index
    recs = recommendation_table(rules, popular)
    recs.to_csv(TAB_DIR / "mba_recommendations.csv", index=False)
    print("\nRecommendations (first 3 popular products):\n",
          recs[recs.customer_buys.isin(popular[:3])].to_string(index=False))

    plots(pairs, rules)
    print(f"\nSaved tables to {TAB_DIR.relative_to(ROOT)} and charts to {FIG_DIR.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
