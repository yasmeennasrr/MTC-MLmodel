"""
09_bundle_opportunities.py
--------------------------
Separates the market basket rules into bundles the business ALREADY sells and NEW bundle ideas.

Runs on the saved outputs of 04_eda.py and 05_market_basket_analysis.py (no database needed):
  outputs/tables/mba_association_rules.csv   all 1,589 rules
  outputs/tables/eda_product_sales.csv       product -> category

Why this step
  Most of the strongest Apriori rules link two sizes or pack types of the SAME product line
  (e.g. Velvet Comfort size 4 -> size 5, LadySoft Maxi -> LadySoft Maxi With Wings).
  Stores already buy these as one range, so they are not new information. The business also
  already sells combo SKUs (Volcano / PAPCO foil + cling film + baking paper kits, the Camp
  Bundle) and "+ FREE" promo packs of a single product.

Each rule is put in one group:
  1. Same product line       -> already sold as a range (sizes / packs of one line)
  2. Already a combo SKU     -> the rule's products are already sold together in one SKU
  3. New: same category      -> two different lines in one category
  4. New: cross-category     -> lines from different categories (the real cross-sell ideas)

Outputs
  outputs/tables/mba_rule_types.csv            every rule with its group and product lines
  outputs/tables/mba_bundle_opportunities.csv  one row per combination of lines, strongest rule
  outputs/tables/mba_existing_bundle_skus.csv  combo SKUs the business already sells
  outputs/tables/mba_recommendations_new_lines.csv  add-on suggestions from other product lines only
  outputs/figures/mba_rule_types.png
"""

import re
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd

import plot_style as ps

ps.apply()

ROOT = Path(__file__).resolve().parents[1]
TAB_DIR = ROOT / "outputs" / "tables"
FIG_DIR = ROOT / "outputs" / "figures"
N_BASKETS = 7846   # orders with at least one purchased line (from 05_market_basket_analysis.py)

# product line = brand + range; sizes and pack types of one line share a line
LINES = [
    (r"darlings advanced", "Darlings Advanced baby diapers"),
    (r"velvet com", "Velvet Comfort baby diapers"),
    (r"jump.?in", "Darlings Jump-In baby pants"),
    (r"active short|n\.active pants", "Active Shorts adult pants"),
    (r"active (large|medium) jumbo", "Active Jumbo adult diapers"),
    (r"darlings-hpi", "Darlings-HPI wet wipes"),
    (r"darlings (wet|water) wipes", "Darlings wet wipes"),
    (r"cotton buds", "Darlings cotton buds"),
    (r"cotton roll", "Active cotton roll"),
    (r"shampoo|cologne", "Darlings baby toiletries"),
    (r"changing mats", "Darlings changing mats"),
    (r"baby soft", "Baby Soft diapers"),
    (r"ladysoft|lady soft", "LadySoft sanitary pads"),
    (r"relax under", "Relax under pads"),
    (r"only facial", "Only facial tissue"),
    (r"only.*towel", "Only hand towels"),
    (r"only (maxi roll|toilet)", "Only toilet paper / maxi roll"),
    (r"trash bag|garbage bags", "Volcano garbage bags"),
    (r"table cover", "Volcano table covers"),
]
# combo SKUs: several different products packed and sold as one item
COMBO_SKU = r"a\.?\s?foil.*film|alu foil\s?\+|camp bundle|\bB[12] \(alu"

GROUPS = ["Same product line (sizes / packs)", "Already a combo SKU",
          "New: same category, different line", "New: cross-category"]


def product_line(name):
    s = name.lower()
    for pattern, line in LINES:
        if re.search(pattern, s):
            return line
    return name   # a product outside the known lines is its own line


def split_itemset(text, names):
    """Rules store itemsets as 'A + B', but product names can contain ' + ' too.
    Match the longest known product names first."""
    if text in names:
        return [text]
    for n in names:
        if text.startswith(n + " + "):
            rest = split_itemset(text[len(n) + 3:], names)
            if rest:
                return [n] + rest
    raise ValueError(f"Cannot split itemset: {text}")


def main():
    rules = pd.read_csv(TAB_DIR / "mba_association_rules.csv")
    products = pd.read_csv(TAB_DIR / "eda_product_sales.csv")
    cat = dict(zip(products.product_name, products.category_name))
    names = sorted(cat, key=len, reverse=True)

    combos = products[products.product_name.str.contains(COMBO_SKU, case=False, regex=True)]
    combos[["product_name", "category_name", "net_sales", "n_orders"]].sort_values(
        "net_sales", ascending=False).to_csv(TAB_DIR / "mba_existing_bundle_skus.csv", index=False)
    # line combinations already covered by a combo SKU (foil + film + baking paper kits)
    combo_categories = {"Aluminum Foil", "Cling Film", "Baking Paper"}

    rules["if_items"] = rules.if_bought.apply(lambda t: split_itemset(t, names))
    rules["then_items"] = rules.then_buys.apply(lambda t: split_itemset(t, names))

    def classify(row):
        items = row.if_items + row.then_items
        lines = {product_line(i) for i in items}
        cats = {cat[i] for i in items}
        if len(lines) == 1:
            return GROUPS[0]
        if cats <= combo_categories:
            return GROUPS[1]
        if len(cats) == 1:
            return GROUPS[2]
        return GROUPS[3]

    rules["group"] = rules.apply(classify, axis=1)
    rules["if_lines"] = rules.if_items.apply(lambda l: " + ".join(sorted({product_line(i) for i in l})))
    rules["then_lines"] = rules.then_items.apply(lambda l: " + ".join(sorted({product_line(i) for i in l})))
    rules["lines"] = rules.apply(lambda r: " + ".join(sorted(
        {product_line(i) for i in r.if_items + r.then_items})), axis=1)
    rules["categories"] = rules.apply(lambda r: " + ".join(sorted(
        {cat[i] for i in r.if_items + r.then_items})), axis=1)
    rules["orders_with_rule"] = (rules.support * N_BASKETS).round().astype(int)
    rules["already_sold"] = rules.group.isin(GROUPS[:2])

    cols = ["group", "already_sold", "if_bought", "then_buys", "if_lines", "then_lines",
            "categories", "support", "orders_with_rule", "confidence", "lift"]
    rules[cols].to_csv(TAB_DIR / "mba_rule_types.csv", index=False)

    # one row per combination of product lines: the rule with the highest lift.
    # Prefer "clean" rules whose if-side and then-side share no line, so the example reads
    # as "buyers of line X also buy line Y" (not "X + Y -> another size of X").
    rules["clean"] = rules.apply(
        lambda r: not set(r.if_lines.split(" + ")) & set(r.then_lines.split(" + ")), axis=1)
    best = (rules.sort_values(["clean", "lift", "confidence"], ascending=False)
                 .groupby("lines", as_index=False).first())
    counts = rules.groupby("lines").size().rename("n_rules")
    best = best.join(counts, on="lines").sort_values(["already_sold", "lift"], ascending=[True, False])
    best[["group", "already_sold", "lines", "categories", "n_rules", "if_lines", "then_lines",
          "if_bought", "then_buys", "support", "orders_with_rule", "confidence", "lift"]].to_csv(
        TAB_DIR / "mba_bundle_opportunities.csv", index=False)

    # recommender that skips the same line: for the products in mba_recommendations.csv,
    # suggest only products from a DIFFERENT line (rules with one product on each side)
    popular = pd.read_csv(TAB_DIR / "mba_recommendations.csv").customer_buys.unique()
    single = rules[(rules.if_items.apply(len) == 1) & (rules.then_items.apply(len) == 1)
                   & (rules.if_lines != rules.then_lines)]
    rows = []
    for p in popular:
        hits = single[single.if_bought == p].sort_values(["confidence", "lift"], ascending=False)
        for rank, (_, r) in enumerate(hits.head(3).iterrows(), 1):
            rows.append({"customer_buys": p, "rank": rank, "recommend": r.then_buys,
                         "recommend_line": r.then_lines, "confidence": round(r.confidence, 3),
                         "lift": round(r.lift, 2)})
    pd.DataFrame(rows).to_csv(TAB_DIR / "mba_recommendations_new_lines.csv", index=False)

    summary = rules.group.value_counts().reindex(GROUPS, fill_value=0)
    print("Rules per group:\n", summary.to_string())
    print(f"\nCombo SKUs already sold: {len(combos)}")
    new = best[~best.already_sold]
    print(f"\nNew bundle ideas: {len(new)} line combinations. Top 12 by lift:")
    print(new[["lines", "n_rules", "support", "confidence", "lift"]].head(12).round(3).to_string(index=False))

    FIG_DIR.mkdir(parents=True, exist_ok=True)
    plt.figure(figsize=(7, 3))
    colors = [ps.GREY, ps.GREY, ps.GREEN_LIGHT, ps.GREEN]
    plt.barh(summary.index[::-1], summary.values[::-1], color=colors[::-1])
    for y, v in enumerate(summary.values[::-1]):
        plt.text(v + 10, y, f"{v:,}", va="center", fontsize=9, color=ps.MUTED)
    plt.grid(axis="x"); plt.grid(axis="y", visible=False)
    plt.title("1,589 association rules: already sold vs new bundle ideas"); plt.xlabel("Rules")
    plt.tight_layout(); plt.savefig(FIG_DIR / "mba_rule_types.png", dpi=150); plt.close()


if __name__ == "__main__":
    main()
