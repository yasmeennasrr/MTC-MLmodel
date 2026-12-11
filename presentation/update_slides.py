"""
update_slides.py
----------------
Adds the model-detail slides to presentation/Final_Presentation.pptx and updates the market basket
and recommendation slides. Numbers are read from outputs/, like report/build_report.py.

Starts from the 13-slide base deck kept in git (commit with the original deck), so it can be rerun:
    python3 presentation/update_slides.py
"""

import json
import re
import subprocess
from io import BytesIO
from pathlib import Path

import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Emu, Pt

ROOT = Path(__file__).resolve().parents[1]
TAB = ROOT / "outputs" / "tables"
RES = ROOT / "outputs" / "model_results"
OUT = ROOT / "presentation" / "Final_Presentation.pptx"
BASE_COMMIT = "fffb6a878c5788281cdc3326e17224332035d47c"   # last commit with the original 13-slide deck

INK, GREEN, MUTED, CORAL = "1A1A1A", "1F5C4A", "5F6B66", "D9603B"
LIGHT, GREYFILL = "EEF3F1", "F2F2F2"
X0, W = 548640, 11091672          # left margin and content width (EMU)
IN = 914400


def rgb(h):
    return RGBColor.from_string(h)


# base deck
base = subprocess.run(["git", "show", f"{BASE_COMMIT}:presentation/Final_Presentation.pptx"],
                      cwd=ROOT, capture_output=True, check=True).stdout
prs = Presentation(BytesIO(base))
assert len(prs.slides) == 13, "expected the original 13-slide deck"
BLANK = prs.slide_layouts[6]


# helpers
def text(slide, x, y, w, h, runs, size=12, color=INK, bold=False, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, spacing=None):
    """runs: str, or list of paragraphs; a paragraph is a str or a list of (text, {fmt}) tuples.
    '**x**' inside a str is bold."""
    tb = slide.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    paras = runs if isinstance(runs, list) else [runs]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        if spacing:
            p.space_after = Pt(spacing)
        parts = para if isinstance(para, list) else [(t, {"bold": j % 2 == 1})
                                                     for j, t in enumerate(re.split(r"\*\*", para))]
        for t, fmt in parts:
            if not t:
                continue
            r = p.add_run()
            r.text = t
            f = r.font
            f.name = "Arial"
            f.size = Pt(fmt.get("size", size))
            f.bold = fmt.get("bold", False) or bold
            f.color.rgb = rgb(fmt.get("color", color))
    return tb


def frame(slide, kicker, title, notes):
    text(slide, X0, 411480, 7315200, 274320, kicker.upper(), size=11, color=GREEN, bold=True)
    text(slide, X0, 685800, W, 1005840, title, size=32, bold=True)
    text(slide, X0, 6400800, 5486400, 228600, "AI in Business  |  Final Project", size=10, color=MUTED)
    text(slide, 11091672, 6400800, 548640, 228600, "0", size=10, color=MUTED)
    slide.notes_slide.notes_text_frame.text = notes


def box(slide, x, y, w, h, fill=LIGHT):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Emu(x), Emu(y), Emu(w), Emu(h))
    s.adjustments[0] = 0.08
    s.fill.solid()
    s.fill.fore_color.rgb = rgb(fill)
    s.line.fill.background()
    s.shadow.inherit = False
    return s


def table(slide, x, y, widths, header, rows, size=11, row_h=0.36, fills=None, colors=None, bold_cols=()):
    """widths in EMU; fills: per-row fill; colors: per-cell colour override {(r, c): hex}."""
    shape = slide.shapes.add_table(len(rows) + 1, len(header), Emu(x), Emu(y), Emu(sum(widths)),
                                   Emu(int(row_h * IN * (len(rows) + 1))))
    tbl = shape.table
    for i, w in enumerate(widths):
        tbl.columns[i].width = Emu(w)
    for r in range(len(rows) + 1):
        tbl.rows[r].height = Emu(int(row_h * IN))
        for c in range(len(header)):
            cell = tbl.cell(r, c)
            val = header[c] if r == 0 else rows[r - 1][c]
            cell.text = ""
            p = cell.text_frame.paragraphs[0]
            run = p.add_run()
            run.text = str(val)
            f = run.font
            f.name = "Arial"
            f.size = Pt(size)
            f.bold = r == 0 or c in bold_cols
            f.color.rgb = rgb((colors or {}).get((r - 1, c), INK) if r else INK)
            cell.margin_left = cell.margin_right = Emu(73152)
            cell.margin_top = cell.margin_bottom = Emu(27432)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            fill = LIGHT if r == 0 else ((fills or [None] * len(rows))[r - 1] or "FFFFFF")
            cell.fill.fore_color.rgb = rgb(fill)
    return shape


def k(v):
    return f"{v / 1000:,.0f}K"


# data
rf = json.loads((RES / "rf_summary.json").read_text())
grid = pd.read_csv(RES / "rf_grid_search.csv")
rules = pd.read_csv(TAB / "mba_rule_types.csv")
opps = pd.read_csv(TAB / "mba_bundle_opportunities.csv")
combos = pd.read_csv(TAB / "mba_existing_bundle_skus.csv")
ksel = pd.read_csv(TAB / "cluster_k_selection.csv")
bp = rf["best_params"]
N = len(rules)
n_same = int((rules.group == "Same product line (sizes / packs)").sum())
n_new = int((~rules.already_sold).sum())
n_new_combos = int((~opps.already_sold).sum())


def best_rule(if_line, then_line):
    m = rules[(rules.if_lines == if_line) & (rules.then_lines == then_line) & ~rules.already_sold]
    return m.sort_values(["lift", "confidence"], ascending=False).iloc[0]


slides = list(prs.slides)
new_slides = {}

# K-Means detail (after slide 8)
s = prs.slides.add_slide(BLANK)
frame(s, "Customers · how the model works", "K-Means on seven customer features",
      "Judy: Here is how the segmentation was built. Each customer is one row with seven features that an "
      "account manager would look at: value, how often they order, how regular they are, basket size, how "
      "many products and categories they buy, and how much comes back. Sales and counts are very skewed, a few "
      "giants and many small accounts, and K-Means works on distances, so we took logs, a signed log for net "
      "sales because it can be negative, and then standardised everything so no feature dominates just "
      "because its numbers are bigger. We created return share ourselves, because raw returns would just "
      "repeat customer size. The next slide shows why we chose four groups. There is no accuracy for clustering, because there are no "
      "right answers to compare with, so we judge it by how compact and well separated the groups are, and "
      "whether they make business sense.")
table(s, X0, 1828800, [1828800, 2743200, 1463040],
      ["Feature", "What it measures", "Prepared as"],
      [["net_sales", "Value (returns included)", "Signed log"],
       ["return_share", "Returns ÷ gross sales (new)", "Share 0–1"],
       ["n_orders", "Frequency", "log(1+x)"],
       ["active_months", "Regularity", "log(1+x)"],
       ["lines_per_order", "Basket size", "log(1+x)"],
       ["n_products", "Range breadth", "log(1+x)"],
       ["n_categories", "Category spread", "log(1+x)"]],
      size=11, row_h=0.36, bold_cols=(0,))
text(s, X0, 4846320, 6035040, 1371600,
     ["**Why log:** a few giant accounts would decide every split. **Why signed log:** net sales can be "
      "negative. **Why scale:** money and counts are in different units; StandardScaler gives each feature "
      "equal weight.",
      "**Settings:** n_init = 10 random starts, random_state = 42."],
     size=11, color=MUTED, spacing=6)
box(s, 7040880, 1828800, 4572000, 1371600)
text(s, 7269480, 1965960, 4114800, 1097280,
     [[("How many groups? ", {"bold": True, "color": GREEN}), ("k = 4 (why: next slide).", {})],
      [("No labels, so no accuracy: ", {"bold": True, "color": CORAL}),
       ("we judge clusters by elbow, silhouette, the PCA picture and business sense.", {})]],
     size=13, spacing=12, anchor=MSO_ANCHOR.MIDDLE)
new_slides["kmeans"] = s

# update MBA slide (old 9)
mba = slides[8]
for sh in list(mba.shapes):
    if sh.has_table:
        x, y = sh.left, sh.top
        sh._element.getparent().remove(sh._element)
    elif sh.has_text_frame and sh.text_frame.text.startswith("7,846 orders"):
        tf = sh.text_frame
        r0 = tf.paragraphs[0].runs[0]
        r0.text = (f"7,846 orders, min support 5%, confidence ≥ 50%, lift ≥ 1.5. {N:,} rules: {n_same} "
                   f"only link sizes of one line (already sold), {n_new} are new ideas.")
rows = [["LadySoft Maxi pads", "LadySoft Maxi With Wings", "90%", "3.2", "Already sold"],
        ["Velvet Comfort size 4", "Velvet Comfort size 5", "79%", "10.7", "Already sold"],
        ["Active Shorts + Relax Under Pads", "Darlings Jump-In baby pants", "72%", "6.6", "NEW"],
        ["Two Facial Tissue packs", "Hand Towels", "52%", "5.3", "NEW"]]
table(mba, x, y, [2286000, 2286000, 1097280, 640080, 1307592],
      ["If the order has", "It also has", "Confidence", "Lift", "Status"], rows, size=12, row_h=0.5,
      fills=[GREYFILL, GREYFILL, None, None],
      colors={(0, 4): MUTED, (1, 4): MUTED, (2, 4): GREEN, (3, 4): GREEN}, bold_cols=(4,))
mba.notes_slide.notes_text_frame.text = (
    "Judy: For market basket analysis, each order is a basket and each product an item. We used Apriori "
    "with a five percent minimum support, at least fifty percent confidence and a lift of at least 1.5. "
    "Support is how often items appear together, confidence is how likely the second item is given the first, "
    "and lift tells us how much more often than chance. Look at the status column. The two strongest-looking "
    "rules, LadySoft Maxi with the winged version and Velvet Comfort size 4 with size 5, are sizes of the same "
    "product line. Stores already order those as a range, so the business already sells them that way. The "
    "useful rules are the ones marked new, which cross product lines and categories. And there are concrete "
    "gaps: 93 Active Shorts buyers have never ordered under pads, and 66 facial tissue buyers have never "
    "bought hand towels.")

# new bundles slide (after MBA)
s = prs.slides.add_slide(BLANK)
frame(s, "Market basket · beyond what we sell", "New bundles the business does not sell yet",
      "Judy: We then separated what the business already sells from what is new. "
      f"{n_same} of the {N:,} rules, about four in ten, only link sizes or pack types of one product line. "
      f"The business also already sells {len(combos)} combo SKUs, mostly foil and cling film kits, and not one "
      "of their products shows up in any rule, so those kits are built around products that customers do not "
      f"buy together. The other {n_new} rules give {n_new_combos} new combinations of product lines. The table "
      "shows the most useful ones. Adult care: stores that buy Active Shorts also buy under pads. Baby "
      "changing: Jump-In pants with changing mats. A paper bundle of hand towels and facial tissue. Baby bath: "
      "cotton roll with Darlings shampoo and cologne. And a party bundle: table covers with garbage bags. "
      "None of these is sold as a bundle today.")
stats = [(f"{n_same}", f"of {N:,} rules only link sizes of one line. Stores already buy these as a range.", MUTED),
         (f"0 of {len(combos)}", "combo SKUs already sold (foil + film kits, Camp Bundle) appear in any rule.", MUTED),
         (f"{n_new} → {n_new_combos}", "new rules, covering new combinations of product lines.", GREEN)]
y = 1828800
for big, small, col in stats:
    text(s, X0, y, 3108960, 548640, big, size=26, color=col if col == GREEN else CORAL if big.startswith("0") else INK, bold=True)
    text(s, X0, y + 530352, 3108960, 640080, small, size=11, color=MUTED)
    y += 1371600
featured = [("Adult care", "Active Shorts adult pants", "Relax under pads"),
            ("Family care", "Active Shorts adult pants + Relax under pads", "Darlings Jump-In baby pants"),
            ("Baby changing", "Darlings Jump-In baby pants", "Darlings changing mats"),
            ("Paper", "Only hand towels", "Only facial tissue"),
            ("Baby bath", "Active cotton roll", "Darlings baby toiletries"),
            ("Party / clean-up", "Volcano table covers", "Volcano garbage bags"),
            ("Mother & baby", "Darlings Advanced baby diapers", "LadySoft sanitary pads")]
label = {"Active Shorts adult pants": "Active Shorts", "Relax under pads": "Relax under pads",
         "Active Shorts adult pants + Relax under pads": "Active Shorts + under pads",
         "Darlings Jump-In baby pants": "Jump-In baby pants", "Darlings changing mats": "Changing mats",
         "Only hand towels": "Hand towels", "Only facial tissue": "Facial tissue",
         "Active cotton roll": "Cotton roll", "Darlings baby toiletries": "Baby shampoo / cologne",
         "Volcano table covers": "Table covers", "Volcano garbage bags": "Garbage bags",
         "Darlings Advanced baby diapers": "Darlings baby diapers", "LadySoft sanitary pads": "LadySoft pads"}
rows = []
for idea, a, b in featured:
    r = best_rule(a, b)
    rows.append([idea, label[a], label[b], f"{r.confidence:.0%}", f"{r.lift:.1f}", "NEW"])
table(s, 3931920, 1828800, [1554480, 2286000, 1965960, 1005840, 640080, 731520],
      ["Bundle", "If the order has", "It also has", "Confidence", "Lift", "Status"], rows,
      size=11, row_h=0.42, colors={(i, 5): GREEN for i in range(len(rows))}, bold_cols=(0, 5))
text(s, 3931920, 5394960, 8184000, 640080,
     f"Strongest rule per pair of product lines. Full list of {n_new_combos} in the report, Appendix A.",
     size=10, color=MUTED)
new_slides["bundles"] = s

# testing method slide
s = prs.slides.add_slide(BLANK)
frame(s, "Forecasting · testing method", "Why we test on the future: time-based cross-validation",
      "Ann: Before tuning anything, we had to decide how to measure accuracy. The usual random train-test "
      "split or shuffled k-fold would put test days between training days, so the model would use the "
      "future to predict the past, and our lag features would leak the answers. Leave-one-out has the same "
      "problem and scores single synthetic days, which mean nothing. One holdout alone is not enough, because "
      "tuning 108 settings on one quarter overfits that quarter. A sliding window would drop January 2024, "
      "our only January before 2025. So we chose expanding-window time-series cross-validation: train on "
      "everything up to a point, validate on the next quarter, three times, then test once on the final "
      "quarter. It matches how the business will use the model, validates on quarters because the business "
      "plans by quarter, keeps every month of our short history, and covers three different seasons. We score "
      "monthly RMSE, R squared and monthly accuracy, which is one hundred percent minus the average absolute "
      "monthly error, so misses in different months cannot cancel out, and the Moving Average is tested on exactly the same folds.")
rows = [["Random train/test split", "Uses the future to predict the past; lags leak", "Rejected"],
        ["Shuffled k-fold CV", "Same leakage; trains on 2025 to predict 2024", "Rejected"],
        ["Leave-one-out", "Leakage; scores single synthetic days", "Rejected"],
        ["One holdout only", "Tuning 108 settings on one quarter overfits it", "Not enough"],
        ["Sliding window", "Drops Jan 2024, our only January before 2025", "Rejected"],
        ["Expanding window + test", "Past → next quarter, 3 folds, then 1 untouched test", "Chosen"]]
table(s, X0, 1828800, [2286000, 3840480, 1188720], ["Option", "Problem for our data", "Verdict"], rows,
      size=11, row_h=0.46, fills=[None] * 5 + [LIGHT],
      colors={**{(i, 2): CORAL for i in range(5)}, (3, 2): CORAL, (5, 2): GREEN}, bold_cols=(2,))
text(s, 8138160, 1828800, 3474720, 320040, "Why it fits our use case", size=15, color=GREEN, bold=True)
text(s, 8138160, 2240280, 3474720, 3931920,
     ["**Copies real use:** train on everything up to now, forecast the next quarter.",
      "**Quarter-sized folds:** purchasing is planned by quarter.",
      "**Keeps all 24 months:** the training window grows from 12 to 21 months.",
      "**3 seasons validated:** Jan–Mar, Apr–Jun, Jul–Sep 2025.",
      "**Honest final score:** Oct–Dec 2025 used once.",
      "**Same folds for the Moving Average:** a fair comparison."],
     size=11, color=INK, spacing=8)
text(s, X0, 5303520, 7315200, 822960,
     ["**Scored on monthly totals** (daily predictions summed): monthly RMSE, R², monthly accuracy = 100% − MAPE (absolute errors, so they cannot cancel out). "
      "**One-sided 5% rule:** test RMSE at most 5% above validation RMSE."],
     size=11, color=MUTED)
new_slides["testing"] = s

# RF features slide
s = prs.slides.add_slide(BLANK)
frame(s, "Forecasting · features", "14 features, all built from the past",
      "Ann: These are the 14 features of the Random Forest, one row per synthetic day. Five are calendar "
      "features for the season and the shape of the month. Six describe past sales: yesterday, a week ago, "
      "the same day last month, and rolling averages and volatility. Three describe past activity: orders and "
      "returns. The key engineering rule is no leakage: every sales feature ends the day before, so the model "
      "only sees what would be known when forecasting. We built a full calendar so that empty days count as "
      "zero and the lags stay aligned, and we filled the first days' missing history with the average so far, "
      "so January 2024 stays in training. Trees do not need scaling, so no further transforms. The most used "
      "features were the 30-day average and the month number: the current level and the season.")
cols = [("Calendar (5)", ["month_num · quarter_num", "synthetic_day", "is_month_start (day ≤ 5)",
                          "is_month_end (day ≥ 26)"], "Season: January peak, December low; shape of the month."),
        ("Past sales (6)", ["sales_lag_1 · lag_7 · lag_30", "sales_roll_mean_7 · roll_mean_30",
                            "sales_roll_std_7"], "Current level, trend and how volatile sales are."),
        ("Past activity (3)", ["orders_lag_1", "orders_roll_mean_7", "returns_lag_1"],
         "Fewer orders or a return wave? Net sales alone cannot tell.")]
x = X0
for title, feats, why in cols:
    box(s, x, 1828800, 3566160, 2286000)
    text(s, x + 228600, 1965960, 3108960, 320040, title, size=15, color=GREEN, bold=True)
    text(s, x + 228600, 2377440, 3108960, 1097280, feats, size=12, spacing=3)
    text(s, x + 228600, 3474720, 3108960, 548640, why, size=11, color=MUTED)
    x += 3566160 + 196596
eng = [("No leakage", "Every lag and rolling window ends the day before. Same-day counts are not used."),
       ("Full calendar", "24 × 30 days built in SQL, so empty days are 0 and lags stay aligned."),
       ("History filled", "Missing 7/30-day lags use the average so far; only day 1 is dropped (719 rows)."),
       ("Synthetic days", "Monthly data split into days (fixed pattern) to get 720 rows; judged on months.")]
x = X0
for t, d in eng:
    text(s, x, 4389120, 2651760, 320040, t, size=13, color=INK, bold=True)
    text(s, x, 4754880, 2651760, 1005840, d, size=11, color=MUTED)
    x += 2811780
text(s, X0, 5852160, W, 320040,
     "Most used by the final forest: 30-day average (≈0.16) and month number (≈0.14). No scaling needed for trees.",
     size=11, color=GREEN, bold=True)
new_slides["features"] = s

# hyperparameter slide
s = prs.slides.add_slide(BLANK)
frame(s, "Forecasting · hyperparameter tuning", f"Grid search: {len(grid)} combinations × 3 folds",
      f"Ann: We tuned five hyperparameters with a full grid search: {len(grid)} combinations, each trained on "
      "the three folds, so 324 forests, ranked by mean monthly validation RMSE. The table shows what we tried "
      "and what won. The split criterion mattered most: absolute error beat squared error by a wide margin, "
      "94 thousand against 151 thousand, because squared error chases the spiky return days and the January "
      "peak. Shallow trees of depth five and leaves of at least five days won, which tells us deeper trees "
      "were memorising noise. Using a square-root share of features per split made the trees more varied. "
      "And 100 trees beat 300, but that is random variation, not a real effect, so we kept the faster one. "
      "The winner was then trained once on months 1 to 21 and tested on the last quarter.")
gs = {p: grid.groupby(grid[p].map(lambda v: "None" if pd.isna(v) else str(int(v)) if isinstance(v, float) else str(v)))
          .mean_val_rmse.min() for p in bp}
rows = [["n_estimators", "Number of trees", "100, 300", str(bp["n_estimators"])],
        ["max_depth", "Depth of each tree", "5, 10, None", str(bp["max_depth"])],
        ["min_samples_leaf", "Min. days per leaf", "1, 5, 10", str(bp["min_samples_leaf"])],
        ["max_features", "Features tried per split", "sqrt, 0.5, 1.0", str(bp["max_features"])],
        ["criterion", "How a split is judged", "squared_error, absolute_error", bp["criterion"]]]
table(s, X0, 1828800, [1920240, 2286000, 2560320, 1554480],
      ["Hyperparameter", "Controls", "Values tried", "Chosen"], rows, size=12, row_h=0.46,
      colors={(i, 3): GREEN for i in range(5)}, bold_cols=(0, 3))
crit = grid.groupby("criterion").mean_val_rmse.min()
text(s, X0, 4846320, 8321040, 1280160,
     [f"**Ranked by mean monthly validation RMSE over the 3 folds.** Best: {k(rf['mean_val_rmse'])} "
      f"(R² {rf['val_r2']:.2f}). random_state = 42 so every combination sees the same random draws.",
      f"2 × 3 × 3 × 3 × 2 = {len(grid)} combinations → {len(grid) * 3} forests trained."],
     size=11, color=MUTED, spacing=6)
text(s, 9052560, 1828800, 2587752, 320040, "What mattered", size=15, color=GREEN, bold=True)
text(s, 9052560, 2240280, 2587752, 3931920,
     [f"**Criterion:** absolute error {k(crit['absolute_error'])} vs squared error {k(crit['squared_error'])}. "
      "Robust to spiky return days.",
      "**Shallow trees (depth 5)** and **leaves ≥ 5 days** stop memorising noise.",
      "**sqrt features** = more varied trees.",
      "**100 vs 300 trees:** random variation; kept the faster one."],
     size=11, spacing=8)
new_slides["hyper"] = s

# influencer slides (after K-Means detail)
FIGS = ROOT / "outputs" / "figures"
inf_main = pd.read_csv(TAB / "cluster_influencers_main.csv")
inf_seg = pd.read_csv(TAB / "cluster_influencers_by_segment.csv")
zsc = pd.read_csv(TAB / "cluster_feature_zscores.csv", index_col=0)
blink = pd.read_csv(TAB / "cluster_basket_link.csv", index_col=0)
chk = pd.read_csv(TAB / "cluster_influencer_checks.csv").iloc[0]
SEG_ORDER = ["Key accounts", "Regular mid-size customers", "Occasional small buyers", "Return/credit-only accounts"]
SEG_SHORT = {"Key accounts": "Key accounts", "Regular mid-size customers": "Regular mid-size",
             "Occasional small buyers": "Occasional small", "Return/credit-only accounts": "Return/credit-only"}
SEG_COL = {"Key accounts": GREEN, "Regular mid-size customers": "6E9C88",
           "Occasional small buyers": "B08D1F", "Return/credit-only accounts": CORAL}


def lvl(seg, f):
    v = zsc.loc[seg, f]
    return "avg" if abs(v) < 0.25 else "high" if v > 0 else "low"


s = prs.slides.add_slide(BLANK)
top3 = inf_main.head(3)
frame(s, "Customers · influencers", "What decides each segment",
      "Judy: K-Means tells us the groups but not why a customer lands in one. So we trained a Random Forest "
      f"that predicts the cluster from the same seven features. It matches K-Means {chk.surrogate_cv_accuracy:.0%} "
      "of the time in cross-validation, and explained it with SHAP values, which split each prediction into the "
      "contribution of each feature. On the left, the main influencers across all segments: net sales, return "
      f"share and number of products carry about {top3['share_%'].sum():.0f} percent of the decision. On the "
      "right, the influencers per segment. Key accounts are decided by range: many products, big orders, many "
      "categories; money follows from that. Regular mid-size customers sit in the middle of the range and order "
      "regularly. Occasional buyers are decided by how rarely they order. And return-only accounts by negative "
      "sales and returns, nothing else.")
s.shapes.add_picture(str(FIGS / "cluster_influencers_main.png"), Emu(X0), Emu(1737360), width=Emu(4846320))
text(s, X0, 4389120, 4846320, 1600200,
     [f"**Surrogate Random Forest** predicts the K-Means cluster with {chk.surrogate_cv_accuracy:.0%} accuracy "
      "(5-fold CV), explained with **SHAP**. Permutation importance and ANOVA give the same top three.",
      "n_categories ranks last: it moves with n_products."],
     size=11, color=MUTED, spacing=6)
interp = {"Key accounts": "Decided by range: many products, big orders, many categories",
          "Regular mid-size customers": "Middle of the range, regular ordering, high sales",
          "Occasional small buyers": "Few orders, few months active; they buy and keep",
          "Return/credit-only accounts": "Negative sales and ~100% returns; nothing else"}
rows = []
for seg in SEG_ORDER:
    rr = inf_seg[inf_seg.segment == seg].sort_values("rank").head(3)
    rows.append([SEG_SHORT[seg], "\n".join(f"{f} ({lvl(seg, f)}) {v:.0f}%" for f, v in zip(rr.feature, rr["share_%"])),
                 interp[seg]])
t = table(s, 5669280, 1737360, [1645920, 2286000, 2057400], ["Segment", "Top 3 influencers", "Interpretation"],
          rows, size=10, row_h=0.95, colors={(i, 0): SEG_COL[sg] for i, sg in enumerate(SEG_ORDER)}, bold_cols=(0,))
t.table.rows[0].height = Emu(int(0.36 * IN))
text(s, 5669280, 5943600, 5989320, 320040, "% = share of the segment's SHAP influence. high/low/avg vs all customers.",
     size=9, color=MUTED)
new_slides["influencers"] = s

s = prs.slides.add_slide(BLANK)
frame(s, "Customers · feature ranking", "How each segment differs from the average customer",
      "Judy: This heatmap ranks the features across the clusters. Each cell is a z-score: how many standard "
      "deviations the segment sits above, in orange, or below, in purple, the average customer. Columns are "
      "ordered by overall influence. Key accounts are far above average on everything to do with range: products, "
      "lines per order and categories, all around plus 1.4. Regular customers are above average on sales and "
      "regularity but exactly average on range. Occasional buyers are below average on frequency. Return-only "
      "accounts are the mirror image: lowest net sales, highest return share. This is what we take into the "
      "market basket analysis: range per order is what produces basket rules.")
s.shapes.add_picture(str(FIGS / "cluster_feature_heatmap.png"), Emu(X0), Emu(1737360), width=Emu(7680960))
bul = []
for seg in SEG_ORDER:
    rr = zsc.loc[seg].abs().sort_values(ascending=False).index[:3]
    bul.append([(SEG_SHORT[seg] + ": ", {"bold": True, "color": SEG_COL[seg]}),
                (", ".join(f"{f} {zsc.loc[seg, f]:+.1f}" for f in rr), {})])
text(s, 8503920, 1828800, 3108960, 320040, "Top 3 features per segment", size=15, color=GREEN, bold=True)
text(s, 8503920, 2286000, 3108960, 2743200, bul, size=11, spacing=10)
text(s, 8503920, 4754880, 3108960, 1280160,
     "Ranked by distance from the average (z-score). Range features (products, lines per order, categories) "
     "set key accounts apart.", size=11, color=MUTED)
new_slides["ranking"] = s

# segments x baskets slide (after bundles)
s = prs.slides.add_slide(BLANK)
ka = blink.loc["Key accounts"]
frame(s, "Market basket · segments", "Segments meet the basket rules",
      "Judy: Here we link the two analyses. The features that define key accounts, number of products, lines "
      "per order and categories, are exactly what basket rules are made of. Key accounts place "
      f"{ka['share_of_orders_%']:.0f} percent of orders but {ka['share_of_lines_%']:.0f} percent of all order "
      "lines, so the rules we found are mostly their buying pattern. That makes them the place to pilot the "
      "three-line bundles. Regular mid-size customers order regularly but buy a narrow range, about 5 lines per "
      "order, so they are the target for range-widening bundles that add the line key accounts already buy. "
      "When we rerun Apriori on each segment's own orders, key accounts produce 868 rules, 333 of them new "
      "cross-line pairs. Mid-size customers produce only 13, and every one links sizes of the same line: they "
      "never buy across lines, which is exactly why range-widening bundles fit them. "
      "Occasional buyers produce no rules at all; their problem is frequency, so small two-line starter "
      "bundles give them a reason to come back. Return-only accounts get no campaign.")
strategy = {"Key accounts": "Pilot 3-line bundles: adult care, family care, mother & baby",
            "Regular mid-size customers": "Range-widening: add the missing line (adult care, paper)",
            "Occasional small buyers": "2-line starter bundles (paper, baby changing) to reorder",
            "Return/credit-only accounts": "No campaign; clean up accounts"}
seg_sum = pd.read_csv(TAB / "mba_rules_by_segment_summary.csv").set_index("segment")
rows = []
for seg in SEG_ORDER:
    r, q = blink.loc[seg], seg_sum.loc[seg]
    rules_txt = f"{q.rules:,} ({q.new_line_rules} new)" if q.rules else "0"
    rows.append([SEG_SHORT[seg], f"{r['share_of_orders_%']:.0f}%", f"{r['share_of_lines_%']:.0f}%",
                 f"{r.median_lines_per_order:.1f}", f"{r.median_categories:.0f}", rules_txt, strategy[seg]])
table(s, X0, 1828800, [1828800, 1005840, 1188720, 1097280, 1005840, 1463040, 3502152],
      ["Segment", "Orders", "Order lines", "Lines / order", "Categories", "Own rules", "Bundle strategy"], rows,
      size=11, row_h=0.55, colors={(i, 0): SEG_COL[sg] for i, sg in enumerate(SEG_ORDER)}, bold_cols=(0,),
      fills=[LIGHT, None, None, GREYFILL])
box(s, X0, 4846320, W, 1188720)
text(s, X0 + 228600, 4983480, W - 457200, 960120,
     [[("The link: ", {"bold": True, "color": GREEN}),
       ("the influencers that define key accounts (n_products, lines_per_order, n_categories) are what Apriori "
        f"counts. Key accounts place {ka['share_of_orders_%']:.0f}% of orders but {ka['share_of_lines_%']:.0f}% "
        "of order lines, so the rules mostly describe their baskets.", {})],
      "Own rules = Apriori rerun on each segment's own orders (new = cross-line pairs). Orders and lines = share "
      "of all orders / lines; lines per order and categories = medians."],
     size=12, spacing=6)
new_slides["segbaskets"] = s

# results slide (old 11): seed check
seeds = pd.read_csv(RES / "rf_seed_check.csv")
res_slide = slides[10]
for sh in res_slide.shapes:
    if sh.has_text_frame and sh.text_frame.text.startswith("Best model"):
        p = sh.text_frame.add_paragraph()
        p.space_before = Pt(6)
        for t, b, c in [("Seed check (20 runs): ", True, GREEN),
                        (f"all {int(seeds.passes_one_sided_rule.sum())} pass the one-sided rule (test at most "
                         f"{seeds.test_minus_val_pct.max():+.1f}% above validation); monthly accuracy always "
                         f"{seeds.test_monthly_accuracy.min():.0f}–{seeds.test_monthly_accuracy.max():.0f}%.", False, INK)]:
            r = p.add_run()
            r.text = t
            r.font.name, r.font.size, r.font.bold = "Arial", Pt(11), b
            r.font.color.rgb = rgb(c)
notes = res_slide.notes_slide.notes_text_frame
notes.text = notes.text + (" We also refitted the chosen model with 20 different random seeds. Monthly accuracy "
    "always stayed between 83 and 87 percent, it always beat the moving average, and every run passed our one-sided "
    "rule. In 18 of 20 runs the test error was even lower than validation, because the January validation "
    "fold is the hardest to forecast. That is why the rule only fails a model whose test error is more than "
    "five percent worse, not one that does better.")

# recommendations slide (old 12)
rec = slides[11]
for sh in rec.shapes:
    if sh.has_text_frame and sh.text_frame.text == "Sell the bundles":
        sh.text_frame.paragraphs[0].runs[0].text = "Launch new bundles"
    if sh.has_text_frame and sh.text_frame.text.startswith("Offer Under Pads"):
        sh.text_frame.paragraphs[0].runs[0].text = ("New cross-line pairs. Pilot with key accounts, "
                                                    "widen mid-size, starters for small buyers.")
notes = rec.notes_slide.notes_text_frame
notes.text = notes.text.replace(
    notes.text[notes.text.find("Fourth"):notes.text.find("Fifth")] if "Fourth" in notes.text and "Fifth" in notes.text else "~~",
    "Fourth, launch new bundles that cross product lines, such as adult care and baby changing, instead of "
    "more sizes of one line, matched to segments: pilot with key accounts, widen the range of mid-size "
    "customers and give occasional buyers small starter bundles. ")

# one-sided overfitting rule in the base slides
def replace_text(slide, old, new):
    for sh in slide.shapes:
        frames = [sh.text_frame] if sh.has_text_frame else []
        if sh.has_table:
            frames = [c.text_frame for row in sh.table.rows for c in row.cells]
        for tf in frames:
            for p in tf.paragraphs:
                for r in p.runs:
                    if old in r.text:
                        r.text = r.text.replace(old, new)


def replace_notes(slide, old, new):
    tf = slide.notes_slide.notes_text_frame
    assert old in tf.text, old
    tf.text = tf.text.replace(old, new)


ma_sum = json.loads((RES / "ma_summary.json").read_text())
replace_text(slides[9], "Test RMSE must be within 5% of validation RMSE, or it counts as overfitting.",
             "Test RMSE may be at most 5% above validation RMSE, or it counts as overfitting.")
replace_text(slides[9], "5% rule", "One-sided 5% rule")
replace_notes(slides[9], "set a rule that validation and test error must be within five percent.",
              "set a one-sided rule: the test error may be at most five percent worse than the validation error.")
replace_text(slides[10], "Val vs test gap", "Test vs val RMSE")
replace_text(slides[10], "n/a", f"{ma_sum['test_minus_val_pct']:+.1f}%")
replace_text(slides[10], "0.03%", f"{rf['test_minus_val_pct']:+.2f}%")
replace_notes(slides[10], "Validation and test errors are almost identical, so it passes our five percent rule.",
              "The test error is almost identical to validation, only 0.03 percent higher, so it passes our "
              "one-sided five percent rule.")
replace_text(slides[12], "Three months is a small test; the 5% check can move by chance.",
             "Three months is a small test; single runs vary with the random seed.")
replace_text(slides[12], "Only monthly and quarterly results are meaningful.", "Only monthly results are meaningful.")
replace_notes(slides[12], "we only trust monthly and quarterly results.", "we only trust monthly results.")

# performance = monthly accuracy (no cancelling errors)
replace_text(slides[9], "Train on days, judge on quarters", "Train on days, judge on months")
replace_notes(slides[9], "only monthly and quarterly totals.", "only monthly totals.")
replace_text(slides[10], "Q4 total error", "Monthly accuracy")
replace_text(slides[10], "+23.1%", f"{ma_sum['test_monthly_accuracy']:.1f}%")
replace_text(slides[10], "+0.3%", f"{rf['test_monthly_accuracy']:.1f}%")
replace_text(slides[10], "months are less accurate than the quarter. December was over-predicted by 135K.",
             f"December was over-predicted by 135K (+29%). Monthly accuracy = 100% − average absolute monthly "
             f"error, so this miss is counted in full.")
replace_notes(slides[10], "and it missed the quarter by 23 percent.",
              f"so its monthly accuracy is only {ma_sum['test_monthly_accuracy']:.0f} percent.")
replace_notes(slides[10], "The Random Forest has half the error and got the quarter total within 0.3 percent.",
              f"The Random Forest has half the error and a monthly accuracy of {rf['test_monthly_accuracy']:.0f} "
              "percent: on average each month is off by about 16 percent. We use absolute monthly errors on "
              "purpose, so an over-forecast in one month cannot hide an under-forecast in another.")
replace_notes(slides[12], "so the five percent check can move by chance.",
              "so single runs vary with the random seed, although all 20 seeds we tried pass the one-sided rule.")

# why 4 clusters (after K-Means detail)
k3 = pd.read_csv(TAB / "cluster_k3_vs_k4.csv", index_col="segment")
s = prs.slides.add_slide(BLANK)
frame(s, "Customers · choosing k", "Why 4 customer groups?",
      "Judy: We tried two to eight groups. The elbow looks at how much tighter the groups get each time we "
      "add one: the big gain is from two to three groups, after that it flattens, so the elbow says three or "
      "four. The silhouette, which measures how clearly customers belong to their group, is best at two and "
      "three and still good at four. So both say three or four. To decide, we ran it with three groups and "
      "looked at what happens. Key accounts, occasional buyers and return-only accounts stay the same, but "
      "the regular mid-size customers get split up: about a hundred are put with the key accounts and the "
      "rest with the occasional buyers. They need their own plan, so we chose four groups.")
drops = (-ksel.inertia.pct_change() * 100)
text(s, X0, 1828800, 5029200, 320040, "1. Both checks say 3 or 4", size=15, color=GREEN, bold=True)
table(s, X0, 2194560, [1280160, 1874520, 1874520], ["Groups", "Elbow: drop", "Silhouette"],
      [[int(r.k), "" if pd.isna(d) else f"−{d:.0f}%", f"{r.silhouette:.2f}"]
       for r, d in zip(ksel.itertuples(), drops) if r.k <= 6],
      size=12, row_h=0.36, fills=[LIGHT if r.k == 4 else None for r in ksel.itertuples() if r.k <= 6])
text(s, X0, 4480560, 5029200, 1554480,
     ["**Elbow:** the big drop is from 2 to 3 groups; after that it flattens.",
      "**Silhouette** (higher = clearer groups): best at 2–3, still good at 4."],
     size=12, color=MUTED, spacing=6)
text(s, 6217920, 1828800, 5422392, 320040, "2. Test: what if we use only 3?", size=15, color=GREEN, bold=True)
k3_rows, k3_cols = [], {}
for i, (seg, r) in enumerate(k3.iterrows()):
    parts = [(int(v), c.replace("k3_group_of_", "")) for c, v in r.drop("customers").items() if v > 0]
    if len(parts) == 1:
        txt = "Stay together"
    else:
        txt = "Split: " + ", ".join(f"{n} → {SEG_SHORT[g].lower()}" for n, g in sorted(parts, reverse=True))
        k3_cols[(i, 2)] = CORAL
    k3_rows.append([SEG_SHORT[seg], int(r.customers), txt])
table(s, 6217920, 2194560, [1737360, 1097280, 2587752], ["Our 4 groups", "Customers", "With 3 groups"],
      k3_rows, size=12, row_h=0.42, bold_cols=(0,), colors=k3_cols)
box(s, 6217920, 4480560, 5422392, 1280160)
text(s, 6400800, 4572000, 5056632, 1097280,
     [[("So we chose 4. ", {"bold": True, "color": GREEN}),
       ("With 3 groups the regular mid-size customers disappear into the key accounts and the occasional "
        "buyers. They need their own plan, so they get their own group.", {})]],
     size=13, anchor=MSO_ANCHOR.MIDDLE)
new_slides["choosek"] = s

# order and page numbers
order = slides[:8] + [new_slides["kmeans"], new_slides["choosek"], new_slides["influencers"], new_slides["ranking"], slides[8],
                      new_slides["bundles"], new_slides["segbaskets"], slides[9],
                      new_slides["testing"], new_slides["features"], new_slides["hyper"]] + slides[10:]
id_list = prs.slides._sldIdLst
els = {int(el.get("id")): el for el in id_list}
order_ids = [sl.slide_id for sl in order]
for el in list(id_list):
    id_list.remove(el)
for sid in order_ids:
    id_list.append(els[sid])
for n, sl in enumerate(prs.slides, 1):
    for sh in sl.shapes:
        if sh.has_text_frame and sh.left == 11091672 and sh.top == 6400800:
            sh.text_frame.paragraphs[0].runs[0].text = str(n)

prs.save(OUT)
print(f"Saved {OUT.relative_to(ROOT)} with {len(prs.slides)} slides")
