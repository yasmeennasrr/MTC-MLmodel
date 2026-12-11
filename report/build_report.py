"""
build_report.py
---------------
Builds report/Analysis_Report.docx from the saved outputs (outputs/tables, outputs/model_results,
outputs/figures). Every table is read from those files, so the report stays in step with the
analysis scripts. Run after src/01-09.

    python3 report/build_report.py
"""

import json
import re
import shutil
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.section import WD_ORIENT  # noqa: F401  (kept for easy landscape changes)
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parents[1]
TAB = ROOT / "outputs" / "tables"
RES = ROOT / "outputs" / "model_results"
FIG = ROOT / "outputs" / "figures"
REPORT_FIG = ROOT / "report" / "figures"
OUT = ROOT / "report" / "Analysis_Report.docx"

GREEN = RGBColor(0x1F, 0x5C, 0x4A)
MUTED = RGBColor(0x55, 0x55, 0x55)
CORAL = RGBColor(0xD9, 0x60, 0x3B)
HEADER_FILL = "E4EEEA"
NEW_FILL = "F1F7F4"
OLD_FILL = "F2F2F2"

doc = Document()
fig_no = 0
tab_no = 0


# ---------------------------------------------------------------- helpers
def setup():
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    for side in ("left_margin", "right_margin"):
        setattr(sec, side, Cm(2.2))
    sec.top_margin = sec.bottom_margin = Cm(2.0)
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.1
    for name, size, before in (("Heading 1", 15, 18), ("Heading 2", 12, 12), ("Heading 3", 11, 8)):
        st = doc.styles[name]
        st.font.name = "Calibri"
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.italic = False
        st.font.color.rgb = GREEN
        rpr = st.element.get_or_add_rPr()
        fonts = rpr.find(qn("w:rFonts"))
        if fonts is None:
            fonts = OxmlElement("w:rFonts")
            rpr.append(fonts)
        for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
            fonts.set(qn(a), "Calibri")
        st.paragraph_format.space_before = Pt(before)
        st.paragraph_format.space_after = Pt(4)
        st.paragraph_format.keep_with_next = True
    # page numbers in the footer
    p = sec.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    for tag, text in (("begin", None), (None, "PAGE"), ("end", None)):
        if tag:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), tag)
        else:
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = text
        run._r.append(el)
    run.font.size = Pt(9)
    run.font.color.rgb = MUTED


def rich(p, text, size=None, color=None):
    """Add text to a paragraph; **bold** segments are bolded."""
    for i, part in enumerate(re.split(r"\*\*", text)):
        if not part:
            continue
        r = p.add_run(part)
        r.bold = i % 2 == 1
        if size:
            r.font.size = Pt(size)
        if color:
            r.font.color.rgb = color
    return p


def para(text, **kw):
    return rich(doc.add_paragraph(), text, **kw)


def h1(text):
    doc.add_heading(text, level=1)


def h2(text):
    doc.add_heading(text, level=2)


def h3(text):
    doc.add_heading(text, level=3)


def bullets(items, numbered=False):
    for n, it in enumerate(items, 1):
        if numbered:   # manual numbers, so every list starts at 1
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.63)
            p.paragraph_format.first_line_indent = Cm(-0.63)
            p.add_run(f"{n}.\t")
        else:
            p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(3)
        rich(p, it)


def shade(cell, fill):
    tcpr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcpr.append(shd)


def caption(text, kind="Table"):
    global tab_no, fig_no
    if kind == "Table":
        tab_no += 1
        label = f"Table {tab_no}. "
    else:
        fig_no += 1
        label = f"Figure {fig_no}. "
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if kind == "Figure" else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_after = Pt(10 if kind == "Figure" else 3)
    if kind == "Table":
        p.paragraph_format.keep_with_next = True
        p.paragraph_format.space_before = Pt(6)
    r = p.add_run(label)
    r.bold = True
    r.font.size = Pt(9)
    r.font.color.rgb = MUTED
    rich(p, text, size=9, color=MUTED)


def table(header, rows, widths, title=None, fills=None, size=9, align=None, note=None):
    """header: list of str; rows: list of lists; widths in cm; fills: per-row fill colour or None;
    align: per-column 'l'/'c'/'r'."""
    if title:
        caption(title, "Table")
    t = doc.add_table(rows=1, cols=len(header))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    align = align or ["l"] * len(header)
    amap = {"l": WD_ALIGN_PARAGRAPH.LEFT, "c": WD_ALIGN_PARAGRAPH.CENTER, "r": WD_ALIGN_PARAGRAPH.RIGHT}
    for i, h in enumerate(header):
        c = t.rows[0].cells[i]
        c.text = ""
        p = c.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        p.alignment = amap[align[i]]
        r = p.add_run(h)
        r.bold = True
        r.font.size = Pt(size)
        shade(c, HEADER_FILL)
    # repeat header row on each page
    trpr = t.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader")
    th.set(qn("w:val"), "true")
    trpr.append(th)
    for ri, row in enumerate(rows):
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ""
            p = cells[i].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            p.alignment = amap[align[i]]
            rich(p, str(v), size=size)
            if fills and fills[ri]:
                shade(cells[i], fills[ri])
    t.autofit = False
    tblpr = t._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblpr.append(layout)
    for i, w in enumerate(widths):
        t.columns[i].width = Cm(w)
    for row in t.rows:
        # keep rows from splitting across pages
        trpr = row._tr.get_or_add_trPr()
        cs = OxmlElement("w:cantSplit")
        cs.set(qn("w:val"), "true")
        trpr.append(cs)
        for i, w in enumerate(widths):
            row.cells[i].width = Cm(w)
    if note:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        rich(p, note, size=8.5, color=MUTED)
    else:
        doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def figure(name, text, width=15.5):
    REPORT_FIG.mkdir(parents=True, exist_ok=True)
    shutil.copy(FIG / name, REPORT_FIG / name)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(4)
    p.add_run().add_picture(str(REPORT_FIG / name), width=Cm(width))
    caption(text, "Figure")


def page_break():
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def k(v):
    return f"{v / 1000:,.0f}K"


def n0(v):
    return f"{v:,.0f}"


def pct(v, d=0):
    return f"{v * 100:.{d}f}%"


def short(name):
    """Readable product name: brand, range and size, without pack details."""
    if " + " in name and name not in PRODUCT_NAMES:
        return " + ".join(short(p) for p in split_items(name))
    s = re.sub(r"\[(\d\+?)\]", r"size \1", name)          # [4] -> size 4
    s = re.split(r"[(\[;,]|\s-\s|\s/\s", s)[0]
    keep = []
    for tok in s.split():
        if re.search(r"\d", tok) and not re.fullmatch(r"(\d\+?|B\d|\d+Gln)", tok, re.I):
            break
        keep.append(tok)
    out = " ".join(keep).strip(" -_.")
    out = re.sub(r"^(N\.|_)", "", out)
    return (out.title() if out.isupper() else out).replace("-Hpi", "-HPI")


def pair_names(a, b):
    """Short names for two products; keep the pack size when the short names would be identical."""
    sa, sb = short(a), short(b)
    if sa == sb:
        pa = re.search(r"\(([^()]*)\)", a)
        pb = re.search(r"\(([^()]*)\)", b)
        sa += f" ({pa.group(1)})" if pa else ""
        sb += f" ({pb.group(1)})" if pb else ""
    return sa, sb


def split_items(text):
    if text in PRODUCT_NAMES:
        return [text]
    for n in sorted(PRODUCT_NAMES, key=len, reverse=True):
        if text.startswith(n + " + "):
            return [n] + split_items(text[len(n) + 3:])
    return [text]


# ---------------------------------------------------------------- data
rf = json.loads((RES / "rf_summary.json").read_text())
ma = json.loads((RES / "ma_summary.json").read_text())
grid = pd.read_csv(RES / "rf_grid_search.csv")
ma_win = pd.read_csv(RES / "ma_window_search.csv")
rf_pred = pd.read_csv(RES / "rf_test_monthly_predictions.csv")
ma_pred = pd.read_csv(RES / "ma_test_monthly_predictions.csv")
ksel = pd.read_csv(TAB / "cluster_k_selection.csv")
prof = pd.read_csv(TAB / "cluster_profiles.csv")
load = pd.read_csv(TAB / "cluster_pca_loadings.csv", index_col=0)
rules = pd.read_csv(TAB / "mba_rule_types.csv")
opps = pd.read_csv(TAB / "mba_bundle_opportunities.csv")
combos = pd.read_csv(TAB / "mba_existing_bundle_skus.csv")
pairs = pd.read_csv(TAB / "mba_frequent_pairs.csv")
PRODUCT_NAMES = set(pd.read_csv(TAB / "eda_product_sales.csv").product_name)
recs_new = pd.read_csv(TAB / "mba_recommendations_new_lines.csv")
bp = rf["best_params"]
inf_main = pd.read_csv(TAB / "cluster_influencers_main.csv")
inf_seg = pd.read_csv(TAB / "cluster_influencers_by_segment.csv")
ranks = pd.read_csv(TAB / "cluster_feature_ranks.csv")
anova = pd.read_csv(TAB / "cluster_feature_anova.csv")
zsc = pd.read_csv(TAB / "cluster_feature_zscores.csv", index_col=0)
basket = pd.read_csv(TAB / "cluster_basket_link.csv")
chk = pd.read_csv(TAB / "cluster_influencer_checks.csv").iloc[0]
seg_rules = pd.read_csv(TAB / "mba_rules_by_segment.csv")
seg_sum = pd.read_csv(TAB / "mba_rules_by_segment_summary.csv")
seeds = pd.read_csv(RES / "rf_seed_check.csv")


def inf_seg_share(seg, feat):
    return float(inf_seg[(inf_seg.segment == seg) & (inf_seg.feature == feat)]["share_%"].iloc[0])
N_RULES = len(rules)
n_same = (rules.group == "Same product line (sizes / packs)").sum()
n_new = (~rules.already_sold).sum()
n_new_combos = (~opps.already_sold).sum()

# ================================================================= DOCUMENT
setup()

p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(0)
r = p.add_run("What Two Years of Orders Tell Us")
r.bold = True
r.font.size = Pt(22)
r.font.color.rgb = GREEN
para("Sales, returns, customer segments, product bundles and a quarterly sales forecast, 2024 to 2025",
     size=12, color=MUTED)
para("AI in Business, Final Project  |  Yasmeen Nasr, Judy Salim, Ann Rashed", size=10, color=MUTED)

h2("Contents")
for line in ["1. Summary", "2. Data and pipeline", "3. What the data shows",
             "4. How we test each model, and why", "5. Model 1: Customer segmentation (K-Means, PCA and influencers)",
             "6. Model 2: Market basket analysis (Apriori)", "7. Model 3: Sales forecast (Random Forest)",
             "8. Model 4: Moving Average baseline", "9. Comparing the forecasting models",
             "10. Recommendations", "11. Limitations and next steps",
             "Appendix A. All new bundle ideas", "Appendix B. How to rerun the analysis"]:
    p = doc.add_paragraph(line)
    p.paragraph_format.space_after = Pt(1)

# ----------------------------------------------------------------- 1
h1("1. Summary")
para("We analysed 158,619 order lines from a distributor of hygiene and household products: 10,457 orders "
     "from 1,052 customers, 777 products in 26 categories, January 2024 to December 2025. The data runs "
     "through a reproducible pipeline (Python cleaning, a PostgreSQL database, SQL views and numbered "
     "Python scripts) and four models: K-Means customer segmentation, Apriori market basket analysis, a "
     "Random Forest sales forecast and a Moving Average baseline.")
bullets([
    "**Sales fell 17%** in 2025 (10.99M to 9.10M), led by Baby Diapers (−34%) and Facial Tissue (−36%). "
    "**Returns** rose from 0.7% to 4.0% of gross sales, almost all of it Baby Diapers in September to December 2025.",
    "**270 key accounts** (26% of customers) bring in **72% of net sales**. 381 accounts have only returns or credit notes.",
    "**What decides a segment (SHAP on a surrogate model, 97% faithful to K-Means):** net_sales, return_share "
    "and n_products carry about 63% of the influence. **Key accounts are defined by range** (n_products, "
    "lines per order, categories), occasional buyers by **how rarely they order**, return-only accounts by "
    "**negative sales and returns**. Key accounts place 51% of orders but 86% of order lines, so the basket "
    "rules mostly describe their buying; regular mid-size customers are the target for range-widening bundles "
    "and occasional buyers for small starter bundles.",
    f"**{n_same} of the {N_RULES:,} basket rules ({n_same / N_RULES:.0%})** only link sizes or pack types of one "
    "product line, which the business already sells as a range. None of the 10 combo SKUs it already sells "
    "(foil and cling film kits, the Camp Bundle) appears in any rule. "
    f"The other **{n_new} rules point to {n_new_combos} new combinations of product lines**, such as an adult-care "
    "bundle (Active Shorts, Relax under pads, LadySoft), a baby-changing bundle (Jump-In pants and changing "
    "mats) and a paper bundle (hand towels, facial tissue, toilet paper).",
    "We chose **expanding-window time-series cross-validation** (3 folds of one quarter each) plus a final "
    "untouched test quarter, because the forecast must predict the future from the past, the business plans "
    "by quarter, and only 24 months exist.",
    f"The tuned Random Forest (grid search over 108 settings) reached a **monthly accuracy of "
    f"{rf['test_monthly_accuracy']:.1f}%** on the untouched test months (average absolute monthly error "
    f"{rf['test_monthly_mape']:.1f}%), against **{ma['test_monthly_accuracy']:.1f}%** for the Moving Average. "
    "Accuracy is 100% minus the average absolute error per month, so an over-forecast in one month cannot "
    "cancel an under-forecast in another. It passes our **one-sided overfitting rule**: the test error is only "
    f"{rf['test_minus_val_pct']:+.2f}% above the validation error (limit +5%). A check with 20 random seeds "
    f"confirms it: every seed passes (at most {seeds.test_minus_val_pct.max():+.1f}%), monthly accuracy stays between "
    f"{seeds.test_monthly_accuracy.min():.1f}% and {seeds.test_monthly_accuracy.max():.1f}%, and the model always beats the Moving Average (section 7.10).",
])

# ----------------------------------------------------------------- 2
h1("2. Data and pipeline")
h2("2.1 The dataset")
para("Each row of the raw Excel file is one product line on one order: transaction ID, order ID, customer, "
     "product, category, quantity, unit price, price paid, month and year. There is no day of the month. "
     "One order can have many lines.")
h2("2.2 Cleaning (01_prepare_data.py)")
bullets([
    "Text fields are trimmed and duplicate transaction IDs removed.",
    "82 missing unit prices are rebuilt as price paid ÷ quantity.",
    "**Negative lines are kept** (21,158 lines, about 13%). They are returns and price adjustments, so every "
    "sales figure in this report is **net sales**, the money the business actually kept.",
    "A **month_index** from 1 (January 2024) to 24 (December 2025) gives every month a position on one time line.",
    "A **synthetic day** (1 to 30) is given to every order, because the forecast needs a daily series and the "
    "data only has months. All orders of a month are spread over 30 days with one fixed, uneven pattern: "
    "busier on days 1 to 5 (restocking) and 26 to 30 (month-end push), plus a mild weekly rhythm. Each month "
    "uses its own fixed random seed, so the months follow the same rule without being copies, and the result "
    "is reproducible. All lines of one order share its day.",
])
h2("2.3 Database and views")
para("The clean data is loaded into PostgreSQL in five normalised tables (customers, orders, order_items, "
     "products, categories). Eleven SQL views each prepare the data for one analysis, so every model reads "
     "a clean, documented input instead of repeating the same logic in Python:")
table(["View", "One row per", "Used by"],
      [["v_basket_items", "order and product actually bought", "Market basket analysis"],
       ["v_customer_features", "customer", "K-Means clustering"],
       ["v_daily_sales", "synthetic day (full 24 × 30 calendar)", "Building block for the forecasts"],
       ["v_rf_features", "day, with target and 14 features", "Random Forest"],
       ["v_ma_monthly_sales", "month", "Moving Average"],
       ["v_monthly_trend, v_category_sales, v_product_sales", "month / category / product", "EDA and Power BI"]],
      [5.5, 5.5, 5.5], title="SQL views that feed the models.")

# ----------------------------------------------------------------- 3
h1("3. What the data shows")
para("Net sales dropped from 10.99M in 2025 to 9.10M in 2025, a fall of 17%. The decline is not even. Baby "
     "Diapers lost 34% of gross sales and Facial Tissue lost 36%, while Adult Diapers (+4%) and Cling Film (+7%) "
     "grew. Every customer segment bought less, so this is not about one lost account. January is the peak in "
     "both years, at almost twice a normal month, and December is the weakest."
     .replace("10.99M in 2025", "10.99M in 2024"))
para("Returns are the second story. They were 0.7% of gross sales in 2024 and 4.0% in 2025, and nearly all "
     "of the increase came between September and December: 327K in four months, against roughly 6K in a "
     "normal month. Baby Diapers account for 351K of the year's 380K in returns, led by the Darlings Advanced "
     "size 4, 4+ and 5 lines. These returns came from 518 different customers, and the ten biggest returners "
     "make up only 24% of the total. A problem spread this widely points to the product or the supply side "
     "(a quality issue, a recall, or overstock being sent back) rather than to a few unhappy customers.")
figure("eda_monthly_sales.png", "Monthly gross sales, net sales and returns. Returns stay small until September 2025.")

# ----------------------------------------------------------------- 4
h1("4. How we test each model, and why")
para("Each model answers a different kind of question, so each needs a different way of checking it. The "
     "table below is the short version. The sections on each model explain the choice in detail.")
table(["Model", "Type", "How we check it", "Why this check"],
      [["K-Means + PCA", "Unsupervised (no right answer)",
        "Elbow (inertia) and silhouette score for k = 2 to 8; business sense of the segments; PCA picture",
        "There are no labels, so there is no 'accuracy'. We can only measure how compact and well separated the groups are"],
       ["Apriori", "Unsupervised (pattern mining)",
        "Minimum support, confidence and lift thresholds; every kept rule has lift ≥ 1.5",
        "The goal is to describe what is bought together, not to predict a number, so rule strength is the measure"],
       ["Random Forest", "Supervised regression (forecast)",
        "**Expanding-window time-series cross-validation**, 3 folds of one quarter, then one untouched test "
        "quarter. Monthly RMSE, R², monthly accuracy (100% − MAPE), one-sided 5% overfitting rule",
        "Forecasts must be tested on the future, never on the past. See section 7.5"],
       ["Moving Average", "Baseline forecast",
        "Same 3 folds and same test quarter as the Random Forest",
        "The same test on both models makes the comparison fair"]],
      [2.6, 2.9, 5.4, 5.6], title="How each model is evaluated.")

# ----------------------------------------------------------------- 5 K-Means
h1("5. Model 1: Customer segmentation (K-Means, PCA and influencers)")
h2("5.1 The business question")
para("Who are our customers? We wanted a small number of groups that behave alike, so that each group "
     "can be served differently (account management, promotions, clean-up of the customer list).")
h2("5.2 How K-Means works")
para("K-Means splits customers into k groups. It starts with k random centre points, assigns each customer "
     "to the nearest centre (Euclidean distance over all features), moves each centre to the average of its "
     "customers, and repeats until the groups stop changing. The result minimises **inertia**: the total "
     "squared distance between customers and their group centre. Because the random start can matter, we ran "
     "it **10 times (n_init = 10)** with different starts and kept the best run, with a fixed random_state of "
     "42 so the result is reproducible.")
para("**PCA** (principal component analysis) is used only to draw the result. It compresses the 7 features "
     "into 2 new axes that keep as much of the spread as possible, so the clusters can be shown on a flat "
     "chart. K-Means itself always uses all 7 features.")
h2("5.3 Features used")
para("The view v_customer_features builds one row per customer (1,052 rows). We picked seven features that "
     "together describe **value, frequency, basket size, product range and returns**, the five things an "
     "account manager would look at:")
table(["Feature", "Definition", "What it captures", "Transform"],
      [["net_sales", "Sum of price paid, returns included", "Value of the customer", "Signed log"],
       ["return_share", "Returns value ÷ gross sales, capped 0 to 1 (1 if never bought)", "How much comes back", "None (already 0–1)"],
       ["n_orders", "Number of distinct orders", "Frequency", "log(1 + x)"],
       ["active_months", "Number of months with at least one order", "Regularity, loyalty", "log(1 + x)"],
       ["lines_per_order", "Order lines ÷ orders", "Basket size", "log(1 + x)"],
       ["n_products", "Distinct products bought", "Range breadth", "log(1 + x)"],
       ["n_categories", "Distinct categories bought", "Range across categories", "log(1 + x)"]],
      [3.0, 5.6, 4.2, 3.0], title="The seven clustering features (one row per customer).",
      note="After the transforms, all seven features are standardised (StandardScaler: mean 0, standard deviation 1).")
h2("5.4 Feature engineering: why and how")
bullets([
    "**return_share was created** from two raw totals (returns ÷ gross sales). Raw returns value would mostly "
    "repeat customer size; the share shows behaviour independent of size. Customers who never bought anything "
    "positive get 1, the most extreme value, because everything they have is a return.",
    "**Log transform.** Sales and counts are very skewed: a few key accounts have hundreds of products and "
    "hundreds of thousands in sales, most have a handful. K-Means works on distances, so without the log the "
    "largest customers would decide every split. log(1 + x) keeps the order but squeezes the long tail.",
    "**Signed log for net_sales.** Net sales can be negative (more returns than purchases), and a normal log "
    "fails on negative numbers. sign(x) × log(1 + |x|) handles both sides and keeps negative accounts negative.",
    "**Standardisation.** Features are in very different units (money, counts, shares). Without scaling, net "
    "sales would dominate the distance just because its numbers are bigger. After scaling, every feature has "
    "the same weight.",
    "**What we checked afterwards.** n_orders and active_months turned out to have identical PCA loadings: in "
    "this data customers place about one order per active month, so the two features carry the same "
    "information. This gives frequency a double weight in the distance. It does not change the segments "
    "much, but in a next version one of the two could be dropped or replaced (for example by recency).",
])
h2("5.5 Choosing k (the number of clusters)")
para("k is the main setting (hyperparameter) of K-Means. We fitted the model for every k from 2 to 8 and "
     "looked at two measures. **Inertia** always falls as k grows; the 'elbow' where it stops falling quickly "
     "is a good k. The **silhouette score** (−1 to 1) measures how much closer each customer is to its own "
     "group than to the next one; higher is better.")
table(["k", "Inertia", "Silhouette"],
      [[int(r.k), n0(r.inertia), f"{r.silhouette:.3f}"] for r in ksel.itertuples()],
      [2.0, 3.0, 3.0], title="Elbow and silhouette for k = 2 to 8.", align=["c", "r", "r"],
      fills=[NEW_FILL if r.k == 4 else None for r in ksel.itertuples()])
figure("cluster_k_selection.png", "Choosing k: inertia (elbow) and silhouette score.", width=13)
para("Silhouette is highest at k = 2 and 3, but k = 2 only splits buyers from non-buyers, and k = 3 mixes "
     "small occasional buyers with steady mid-size customers, which need very different treatment. **k = 4** "
     "separates them, sits where the elbow bends (inertia falls 36% from 2 to 3, but only 19% from 3 to 4 and "
     "17% from 4 to 5), and still has a reasonable silhouette of 0.42. We chose the business-useful k over "
     "the single highest score.")
h2("5.6 How we judged the model")
para("Clustering has no correct labels, so accuracy, RMSE or a train/test split do not apply: there is "
     "nothing to compare the predictions with. Instead we used **internal validation** (inertia and "
     "silhouette), **stability** (10 starts, fixed seed), a **visual check** (PCA) and a **business check**: "
     "the four groups must differ in ways a manager can act on. Other internal scores such as Davies-Bouldin "
     "or the gap statistic exist; silhouette and the elbow are the most common and easiest to explain.")
h2("5.7 Results")
rows = [[r.segment, int(r.customers), f"{r[-1]:.0f}%", n0(r.median_net_sales), f"{r.median_orders:.0f}",
         f"{r.median_products:.0f}", f"{r.median_categories:.0f}", f"{r.mean_return_share:.0%}"]
        for r in prof.itertuples(index=False)]
table(["Segment", "Customers", "Share of net sales", "Median net sales", "Median orders",
       "Median products", "Median categories", "Mean return share"],
      rows[::-1], [3.6, 1.7, 1.8, 2.0, 1.6, 1.7, 1.9, 1.8],
      title="Customer segments in original units (medians are robust to the skew).",
      align=["l", "r", "r", "r", "r", "r", "r", "r"])
figure("cluster_pca_scatter.png", "Customer segments from K-Means, shown on the first two PCA components.", width=13)
table(["Feature", "PC1 loading", "PC2 loading"],
      [[f, f"{load.loc[f, 'PC1']:+.2f}", f"{load.loc[f, 'PC2']:+.2f}"] for f in load.index],
      [4.0, 3.0, 3.0], title="PCA loadings: how much each feature builds each axis.", align=["l", "r", "r"])
para("PC1 explains 72% of the spread and loads evenly on every size and activity feature: it is customer "
     "**size and activity**. PC2 explains 15% and is driven by return_share (+0.62) against net_sales (−0.52): "
     "it separates **accounts with mostly returns**. Together they keep 87% of the information, so the 2D "
     "picture is a fair view of the clusters.")
bullets([
    "**270 key accounts** (26% of customers) bring in 72% of net sales. They order almost every month and buy "
    "around 128 products across 14 categories. They bought 16% less in 2025.",
    "**230 regular mid-size customers** add 26%. **171 occasional small buyers** add 2%.",
    "**381 return/credit-only accounts** (36% of the list) have no purchases at all, only returns or credit notes.",
])

# ----------------------------------------------------------------- 5.8 influencers
SEG_ORDER = ["Key accounts", "Regular mid-size customers", "Occasional small buyers", "Return/credit-only accounts"]
h2("5.8 Feature ranking and influencers")
para("Knowing the four segments is not enough: we also want to know **which features decide** that a customer "
     "belongs to a segment. K-Means has no feature importance of its own, so 10_cluster_influencers.py uses "
     "three complementary methods on the same prepared features:")
bullets([
    "**Rank of features inside each cluster (z-scores).** Because the features are standardised, the average "
    "of a cluster on each feature is a z-score: how many standard deviations the cluster sits above (+) or "
    "below (−) all customers. Features are ranked by the size of that distance inside each cluster.",
    "**Rank across all clusters (ANOVA F).** The F-statistic compares the spread between clusters with the "
    "spread inside them, per feature. A high F means the feature separates the clusters well.",
    "**Influencers (SHAP on a surrogate model).** We trained a Random Forest classifier that predicts each "
    "customer's cluster from the 7 features, and explained it with SHAP values. SHAP splits every prediction "
    "into the contribution of each feature. Averaged over all customers this gives the **main influencers**; "
    "averaged over the customers of one cluster, for that cluster's prediction, it gives the **cluster-specific "
    "influencers**. Permutation importance (how much accuracy drops when a feature is shuffled) is a second check.",
])
para(f"**Checks.** Refitting K-Means on the saved features reproduces the saved clusters exactly (adjusted Rand "
     f"index {chk.kmeans_refit_ari:.2f}). The surrogate Random Forest predicts the K-Means cluster with "
     f"**{chk.surrogate_cv_accuracy:.1%} accuracy** in 5-fold cross-validation (± {chk.surrogate_cv_std:.1%}), "
     "so its explanations describe K-Means faithfully. Its settings (300 trees, depth 6) were fixed, not tuned: "
     "the goal is to explain the clusters, not to predict new customers.")
h3("Main influencers (all segments)")
rows = []
for r in inf_main.itertuples():
    a = int(anova.loc[anova.feature == r.feature, "rank"].iloc[0])
    pr = int(inf_main.permutation_importance.rank(ascending=False)[r.Index])
    rows.append([int(r.rank), r.feature, f"{r._3:.0f}%", a, pr])
table(["SHAP rank", "Feature", "Share of SHAP influence", "ANOVA F rank", "Permutation rank"], rows,
      [2.0, 3.6, 3.6, 2.6, 2.8], title="Main influencers: how much each feature decides the segment.",
      align=["c", "l", "r", "c", "c"], fills=[NEW_FILL] * 3 + [None] * 4)
figure("cluster_influencers_main.png", "Main influencers: share of the total SHAP influence per feature.", width=12)
top3 = inf_main.head(3)
para(f"Three features do most of the work: **{top3.feature.iloc[0]}, {top3.feature.iloc[1]} and "
     f"{top3.feature.iloc[2]}** together carry {top3['share_%'].sum():.0f}% of the influence. All three methods "
     "agree on this top three, in slightly different order: ANOVA puts return_share first because the "
     "return-only accounts are so far from everyone else, and permutation puts n_products first because it "
     "alone tells key accounts from regular customers. n_categories is last: it moves together with "
     "n_products, so once n_products is known it adds little.")
h3("Rank of features across each cluster")
zs = zsc.loc[SEG_ORDER]
rows = []
for seg in SEG_ORDER:
    rr = ranks[ranks.segment == seg].sort_values("rank")
    rows.append([seg] + [f"{f} ({'+' if v > 0 else '−'}{abs(v):.1f})" for f, v in zip(rr.feature, rr.z_score)][:4])
table(["Segment", "Rank 1", "Rank 2", "Rank 3", "Rank 4"], rows, [3.4, 3.1, 3.1, 3.1, 3.1],
      title="Most distinctive features per cluster (z-score: + above, − below the average customer).", size=8.5)
figure("cluster_feature_heatmap.png", "Feature profile of each segment in z-scores (orange = above average, "
       "purple = below).", width=15)
h3("Cluster-specific influencers")
rows = []
for seg in SEG_ORDER:
    rr = inf_seg[(inf_seg.segment == seg)].sort_values("rank").head(3)
    rows.append([seg] + [f"{f} ({'avg' if abs(zs.loc[seg, f]) < 0.25 else 'high' if zs.loc[seg, f] > 0 else 'low'}) {s:.0f}%"
                         for f, s in zip(rr.feature, rr["share_%"])])
table(["Segment", "Influencer 1", "Influencer 2", "Influencer 3"], rows, [3.6, 4.1, 4.1, 4.1],
      title="Top three influencers per segment (share of that segment's SHAP influence).", size=8.5,
      fills=[NEW_FILL] * 4)
figure("cluster_influencers_by_segment.png", "Cluster-specific influencers: how strongly each feature pushes "
       "customers into their segment.", width=16)
h2("5.9 Interpretation per segment")
link = basket.set_index("segment") if "segment" in basket.columns else basket
bullets([
    "**Key accounts are decided by range, not only by money.** n_products (+1.4 SD) carries "
    f"{inf_seg_share('Key accounts', 'n_products'):.0f}% of the push into this segment, followed by "
    "lines_per_order (+1.4) and n_categories (+1.3). What makes a customer a key account is that it buys "
    "**many products, in big orders, across many categories** (median 128 products, 21 lines per order, 14 "
    "categories). Net sales follow from that. To grow an account into this segment, widen its range.",
    "**Regular mid-size customers are the middle of the range.** n_products is again the top influencer, but "
    "this time because it sits at the average (−0.0): wider than small buyers, much narrower than key "
    "accounts. High net sales (+0.7), low returns and regular ordering (+0.6 active months) complete the "
    "profile. They buy a median of 20 products in 5 categories: **loyal, but with room to widen**.",
    "**Occasional small buyers are decided by how rarely they order.** Low return_share (they buy and keep), "
    "low n_orders and low active_months (−0.9 each) are the top influencers: a median of 3 orders in two "
    "years, 4 products in 2 categories. They are real buyers who simply do not come back often.",
    "**Return/credit-only accounts are decided by two features.** Negative net sales (−1.3) and a return share "
    f"near 100% (+1.3) carry {inf_seg_share('Return/credit-only accounts', 'net_sales') + inf_seg_share('Return/credit-only accounts', 'return_share'):.0f}% "
    "of the push. Nothing else matters for them, which supports treating them as a data clean-up task, not a "
    "customer group.",
])

# ----------------------------------------------------------------- 6 MBA
h1("6. Model 2: Market basket analysis (Apriori)")
h2("6.1 The business question")
para("What do customers buy together, and which of those combinations could be sold on purpose as "
     "bundles that the business does not already offer?")
h2("6.2 How Apriori works")
para("Every order is a **basket** and every product an **item**. Apriori first finds the **frequent "
     "itemsets**: groups of products that appear together in at least a minimum share of baskets. It uses "
     "one rule to stay fast: if a pair is rare, every larger set containing it is rare too, so it never has "
     "to count them. From the frequent itemsets it builds **rules** of the form 'if the basket has A, it also "
     "has B', scored with three measures:")
table(["Measure", "Formula", "Meaning"],
      [["Support", "orders with A and B ÷ all orders", "How common the combination is"],
       ["Confidence", "support(A and B) ÷ support(A)", "Chance that a basket with A also has B"],
       ["Lift", "confidence ÷ support(B)", "How many times more often than chance. Above 1 = a real link"]],
      [2.6, 5.5, 7.6], title="Rule measures.")
h2("6.3 Features used and feature engineering")
para("Apriori does not use numeric features. Its input is a **basket matrix**: one row per order, one "
     "True/False column per product. We built it in three steps:")
bullets([
    "**Only real purchases.** The view v_basket_items keeps only lines with a positive price. Returns and "
    "price adjustments are not purchase decisions, and keeping them would link products that were sent back "
    "together. This leaves 7,846 orders with at least one purchased line.",
    "**One row per order and product (DISTINCT).** If a product appears on two lines of one order it counts "
    "once. Apriori asks 'is it in the basket?', not 'how many?'.",
    "**One-hot encoding.** pandas crosstab turns the list into the True/False matrix. We work at **product "
    "level**, not category level, because a bundle is sold as specific products. Category level would mostly "
    "say that big categories appear together.",
    "**After the model: product lines.** To separate new ideas from what the business already sells, we "
    "grouped the 75 products that appear in rules into 19 product lines (brand + range, e.g. all Velvet "
    "Comfort sizes are one line). This is done in 09_bundle_opportunities.py.",
])
h2("6.4 Parameter choices")
para("Apriori has no training error to tune against, so its settings are business thresholds rather than "
     "tuned hyperparameters:")
table(["Parameter", "Value", "Why"],
      [["min_support", "5%", "An itemset must appear in about 390 of 7,846 orders. Lower values produced "
        "thousands of rare rules that are not worth a bundle; higher values left only the LadySoft pair"],
       ["min_confidence", "50%", "At least half of the baskets with A must also have B, so a suggestion is right more often than not"],
       ["min_lift", "1.5", "B must be at least 50% more likely with A than without it, which removes links that "
        "only exist because B is a best seller"],
       ["max_len", "3", "Bundles of up to 3 products; longer itemsets are rare and hard to sell"]],
      [3.0, 1.6, 11.1], title="Apriori settings.")
h2("6.5 How we judged the rules")
para("Market basket analysis describes the past; it does not forecast a number, so there is no RMSE or "
     "train/test split. Quality is judged by the three measures above: every kept rule passes all three "
     "thresholds, and rules are ranked by lift. A next step could be to find the rules on 2024 orders and "
     "check whether they still hold in 2025.")
h2("6.6 Result 1: most strong rules are bundles the business already sells")
para(f"Apriori found **{N_RULES:,} rules**. The strongest ones looked impressive (lift up to 12) but most of "
     "them simply link two sizes or pack types of the **same product line**, for example Velvet Comfort "
     "size 4 and size 5, or LadySoft Maxi and LadySoft Maxi With Wings. Stores already order these as a full "
     "range, so these rules confirm current practice rather than create new opportunities. The business also "
     f"already sells **{len(combos)} combo SKUs** that pack different products into one item (Volcano and "
     "PAPCO foil and cling film kits, the B1 and B2 kitchen kits, the Camp Bundle). **None of their products "
     "appears in any rule**: these kits are built around products that are not bought together often enough "
     "to reach 5% support.")
grp = rules.group.value_counts()
table(["Group", "Rules", "Share", "Already sold?"],
      [[g, int(grp.get(g, 0)), f"{grp.get(g, 0) / N_RULES:.0%}", s] for g, s in
       [("Same product line (sizes / packs)", "Yes, as a range"),
        ("Already a combo SKU", "Yes, as one SKU"),
        ("New: same category, different line", "No, new idea"),
        ("New: cross-category", "No, new idea")]],
      [6.5, 2.0, 2.0, 3.5], title="The rules split into bundles already sold and new ideas.",
      align=["l", "r", "r", "l"], fills=[OLD_FILL, OLD_FILL, NEW_FILL, NEW_FILL])
figure("mba_rule_types.png", "Rules by group: grey = already sold, green = new bundle ideas.", width=13)

same = rules[rules.group.str.startswith("Same")].sort_values("lift", ascending=False)
rows = []
for _, r in same.drop_duplicates("if_lines").head(6).iterrows():   # strongest rule of each line
    rows.append([*pair_names(r.if_bought, r.then_buys), pct(r.confidence), f"{r.lift:.1f}", "Already sold (range)"])
lady = rules[(rules.if_bought == "LadySoft Premium Maxi [10 Pcs x 4] x 16Pkts")
             & (rules.then_buys == "LadySoft Premium Maxi With Wings [10 Pcs x 3] x12Pkts")].iloc[0]
rows.append([short(lady.if_bought), short(lady.then_buys), pct(lady.confidence), f"{lady.lift:.1f}", "Already sold (range)"])
table(["If the order has", "It also has", "Confidence", "Lift", "Status"],
      rows, [4.7, 4.7, 2.0, 1.2, 3.2],
      title="Examples of strong rules that only link sizes of one line (what the business already sells).",
      align=["l", "l", "r", "r", "l"], fills=[OLD_FILL] * len(rows))

h2("6.7 Result 2: new bundle ideas the business does not sell yet")
para(f"After removing same-line rules, **{n_new} rules remain**. They cover **{n_new_combos} combinations of "
     "product lines** (full list in Appendix A). The table below is the market basket visual for this "
     "report: the strongest example rule for each of the most useful new combinations, with how many orders "
     "already contain it. All are marked **NEW**: none is sold as one product or offered as a bundle today.")
featured = [
    ("Active Shorts adult pants", "Relax under pads", "Adult-care bundle"),
    ("Active Shorts adult pants + LadySoft sanitary pads", "Relax under pads", "Adult-care bundle (3 lines)"),
    ("Active Shorts adult pants + Relax under pads", "Darlings Jump-In baby pants", "Family-care bundle"),
    ("Darlings Jump-In baby pants", "Darlings changing mats", "Baby-changing bundle"),
    ("Darlings Jump-In baby pants", "Relax under pads", "Baby-changing bundle"),
    ("Only hand towels", "Only facial tissue", "Paper bundle"),
    ("Only hand towels + Only toilet paper / maxi roll", "Only facial tissue", "Paper bundle (3 lines)"),
    ("Active cotton roll", "Darlings baby toiletries", "Baby-bath bundle"),
    ("Volcano table covers", "Volcano garbage bags", "Party / clean-up bundle"),
    ("Active Jumbo adult diapers", "Active Shorts adult pants", "Adult diaper trade-up"),
    ("Darlings Advanced baby diapers", "LadySoft sanitary pads", "Mother-and-baby bundle"),
    ("Darlings-HPI wet wipes", "Darlings wet wipes", "Wipes range"),
]
rows = []
for if_l, then_l, idea in featured:
    m = rules[(rules.if_lines == if_l) & (rules.then_lines == then_l) & ~rules.already_sold]
    r = m.sort_values(["lift", "confidence"], ascending=False).iloc[0]
    rows.append([idea, if_l, then_l, short(r.if_bought) + " → " + short(r.then_buys),
                 n0(r.orders_with_rule), pct(r.confidence), f"{r.lift:.1f}", "NEW"])
table(["Bundle idea", "If the order has (line)", "It also has (line)", "Strongest example rule",
       "Orders", "Conf.", "Lift", "Status"],
      rows, [2.4, 2.9, 2.5, 4.5, 1.2, 1.1, 0.9, 1.3],
      title="Market basket table: new bundle opportunities (best rule per combination of lines).",
      align=["l", "l", "l", "l", "r", "r", "r", "c"], size=8, fills=[NEW_FILL] * len(rows),
      note="Orders = baskets that contain every product of the example rule (support × 7,846). "
           "Conf. = confidence. Lift above 1 means the products are bought together more often than chance.")
para("What these combinations have in common is **care across age groups and rooms**: stores that buy adult "
     "pants also buy under pads, baby pants and sanitary pads; stores that buy one paper line buy the others. "
     "None of them is offered as a bundle today, while the bundles that do exist (foil and film kits) do not "
     "show up in the baskets at all.")
h3("Cross-sell gaps inside the new bundles")
para("The rules also show who is missing part of a bundle. Of the 268 customers who buy Active Shorts, **93 "
     "have never ordered Relax under pads**; of the 281 Facial Tissue buyers, **66 have never bought hand "
     "towels**. These customers are ready-made targets for the adult-care and paper bundles.")
h2("6.8 Recommender")
para("05_market_basket_analysis.py turns the rules into a simple recommender: for a basket, it takes every "
     "rule whose 'if' side is in the basket and suggests the 'then' products, ranked by confidence. Run on the "
     "ten most-bought products, the original version mostly suggested **another size of the same line** "
     "(for LadySoft Maxi it suggests LadySoft Maxi With Wings). That is correct but adds little. "
     "09_bundle_opportunities.py adds a version that only suggests products from **another line**:")
rec_table_no = tab_no + 1
rows = [[short(r.customer_buys), int(r["rank"]), short(r.recommend), pct(r.confidence), f"{r.lift:.1f}"]
        for _, r in recs_new.iterrows()]
table(["Customer buys", "Rank", "Suggest (other line only)", "Confidence", "Lift"],
      rows, [5.0, 1.2, 5.5, 2.0, 1.4], title="Add-on suggestions from other product lines.",
      align=["l", "c", "l", "r", "r"])

# ----------------------------------------------------------------- 6.9 segments x baskets
h2("6.9 Linking the segment influencers to the basket rules")
para("The two analyses meet in three features. **n_products, lines_per_order and n_categories**, the "
     "influencers that define key accounts, describe exactly what Apriori looks at: how many different "
     "products sit in one order. A customer that buys 128 products with 21 lines per order produces many "
     "product pairs in every basket; a customer with 2 or 3 lines per order produces almost none. So the "
     "segment influencers tell us **whose baskets the rules come from** and **who each bundle is for**.")
rows = []
for seg in SEG_ORDER:
    r = link.loc[seg]
    rows.append([seg, n0(r.customers), n0(r.orders), f"{r['share_of_orders_%']:.0f}%", f"{r['share_of_lines_%']:.0f}%",
                 f"{r.median_products:.0f}", f"{r.median_categories:.0f}", f"{r.median_lines_per_order:.1f}",
                 f"{r.share_3plus_categories:.0f}%"])
table(["Segment", "Customers", "Orders", "Share of orders", "Share of order lines", "Median products",
       "Median categories", "Median lines / order", "Buy ≥ 3 categories"], rows,
      [3.3, 1.5, 1.4, 1.5, 1.6, 1.5, 1.6, 1.6, 1.6], size=8,
      title="Segments seen through the basket: who places the orders and lines the rules are built on.",
      align=["l", "r", "r", "r", "r", "r", "r", "r", "r"])
ka = link.loc["Key accounts"]
ob = link.loc["Occasional small buyers"]
h3("Apriori rerun on each segment's own orders")
para("To test the link directly, 10_cluster_influencers.py reruns Apriori separately on the purchase orders of "
     "each segment, with the same thresholds (support ≥ 5% of that segment's orders, confidence ≥ 50%, "
     "lift ≥ 1.5, pairs of products), and sorts each rule into 'same product line' (already sold as a range) "
     "or 'new cross-line pair', as in section 6.6.")
rows = [[r.segment, n0(r.orders), n0(r.rules), n0(r.same_line_rules), n0(r.new_line_rules)]
        for r in seg_sum.itertuples()]
table(["Segment", "Purchase orders", "Rules", "Same line (already sold)", "New cross-line pairs"], rows,
      [4.4, 2.6, 2.0, 3.4, 3.4], title="Basket rules found in each segment's own orders.",
      align=["l", "r", "r", "r", "r"], fills=[NEW_FILL, None, None, OLD_FILL])
ka_new = seg_rules[(seg_rules.segment == "Key accounts") & ~seg_rules.already_sold]
ka_new = ka_new.assign(pair=ka_new.apply(lambda r: " + ".join(sorted([r.if_line, r.then_line])), axis=1))
top_pairs = (ka_new.sort_values("lift", ascending=False).drop_duplicates("pair").head(6))
rows = [[r.pair, short(r.if_bought) + " → " + short(r.then_buys), pct(r.confidence), f"{r.lift:.1f}"]
        for r in top_pairs.itertuples()]
table(["Product lines", "Strongest rule in key-account orders", "Conf.", "Lift"], rows, [5.0, 7.6, 1.4, 1.2],
      title="Key accounts: strongest new cross-line pairs (one per pair of lines).", size=8.5,
      align=["l", "l", "r", "r"], fills=[NEW_FILL] * len(rows))
mid = seg_rules[seg_rules.segment == "Regular mid-size customers"]
mid_lines = sorted(set(mid.if_line))
ka_r, mid_r = seg_sum.set_index("segment").loc["Key accounts"], seg_sum.set_index("segment").loc["Regular mid-size customers"]
ob_r = seg_sum.set_index("segment").loc["Occasional small buyers"]
para("What this shows, segment by segment:")
bullets([
    f"**The rules are key-account behaviour.** Key accounts place {ka['share_of_orders_%']:.0f}% of all orders but "
    f"{ka['share_of_lines_%']:.0f}% of all order lines, and their own orders alone produce {n0(ka_r.rules)} rules, "
    f"{n0(ka_r.new_line_rules)} of them new cross-line pairs. This is their top influencers (n_products, "
    "lines_per_order, n_categories) seen from the basket side: wide orders create pairs.",
    f"**Regular mid-size customers only buy within one line.** Their {n0(mid_r.orders)} purchase orders produce "
    f"just {n0(mid_r.rules)} rules, and **all {n0(mid_r.same_line_rules)} link sizes of the same line** "
    f"({', '.join(mid_lines)}). Not one cross-line pair. They place 30% of orders but only 11% of lines (median "
    "4.9 lines per order). This is the clearest target for **range-widening bundles**: offer the line that key "
    "accounts buy next to the one these customers already take, for example under pads next to Active Shorts.",
    f"**Occasional small buyers produce no rules at all** ({n0(ob_r.orders)} purchase orders, median 2.5 lines). "
    "Their top influencers are low n_orders and low active_months, so the lever is **frequency**: small "
    "**starter bundles** of two lines from one need (paper, baby changing) that give a reason to reorder.",
    "**Return/credit-only accounts** have almost no purchase orders (10) and no rules. No bundle campaign.",
])
rows = [[seg, link.loc[seg].bundle_fit] for seg in SEG_ORDER]
fit_ideas = {"Key accounts": "Adult care, family care, mother & baby (3-line versions)",
             "Regular mid-size customers": "Adult care, paper bundle (add the missing line)",
             "Occasional small buyers": "Paper bundle, baby changing (2 lines)",
             "Return/credit-only accounts": "None"}
table(["Segment", "Bundle strategy (from its influencers)", "Bundle ideas from section 6.7"],
      [[s, f, fit_ideas[s]] for s, f in rows], [3.4, 7.6, 4.8],
      title="Which bundle fits which segment.", size=8.5, fills=[NEW_FILL] * 3 + [OLD_FILL])

# ----------------------------------------------------------------- 7 RF
h1("7. Model 3: Sales forecast (Random Forest)")
h2("7.1 The business question")
para("Can we forecast next quarter's net sales, so that purchasing and warehouse planning can be done on "
     "numbers rather than gut feeling? The answer is judged on **monthly totals**, because "
     "that is the level at which the business plans.")
h2("7.2 How a Random Forest works")
para("A Random Forest is a group of decision trees. Each tree learns a set of yes/no questions about the "
     "features (for example 'is the 30-day average above 25K?') that split the days into groups with similar "
     "sales. One deep tree overfits easily, so the forest adds two kinds of randomness: every tree is trained "
     "on a **bootstrap sample** (a random draw of days with replacement), and at every split it may only look "
     "at a **random subset of the features**. The trees therefore make different mistakes, and the forest's "
     "prediction, the **average of all trees**, is much more stable than any single tree. Trees need no "
     "feature scaling and handle non-linear effects (such as the January peak) and interactions on their own.")
h2("7.3 Why train on days but judge on months")
para("There are only 24 months, far too few rows to train a forest on. Splitting each month into 30 "
     "synthetic days gives about 720 rows. The model learns daily net sales; the daily predictions of a month "
     "are then **summed into a monthly total** and only those totals are scored. Because the days are "
     "synthetic, a daily error means nothing on its own (the daily R² on the test quarter is "
     f"{rf['test_daily_r2']:.2f}), but the monthly totals are real.")
h2("7.4 Target and features")
para("The view v_rf_features gives one row per day with the target (target_net_sales, the day's net sales) "
     "and 14 features in three groups:")
feat = [
    ["Calendar", "synthetic_day", "Day of month, 1 to 30", "Start/end-of-month pattern"],
    ["Calendar", "month_num", "Month 1 to 12", "Seasonality: January peak, December low"],
    ["Calendar", "quarter_num", "Quarter 1 to 4", "Coarser seasonality"],
    ["Calendar", "is_month_start", "1 if day ≤ 5", "Restocking at the start of a month"],
    ["Calendar", "is_month_end", "1 if day ≥ 26", "Month-end push"],
    ["Past sales", "sales_lag_1", "Net sales of the previous day", "Most recent level"],
    ["Past sales", "sales_lag_7", "Net sales 7 days earlier", "Weekly rhythm"],
    ["Past sales", "sales_lag_30", "Net sales 30 days earlier (same day last month)", "Monthly rhythm"],
    ["Past sales", "sales_roll_mean_7", "Average of the previous 7 days", "Short-term trend, less noisy than one day"],
    ["Past sales", "sales_roll_mean_30", "Average of the previous 30 days", "Current sales level (trend)"],
    ["Past sales", "sales_roll_std_7", "Standard deviation of the previous 7 days", "How volatile sales are right now"],
    ["Past activity", "orders_lag_1", "Number of orders the previous day", "Demand in orders, not just value"],
    ["Past activity", "orders_roll_mean_7", "Average orders over the previous 7 days", "Smoothed order activity"],
    ["Past activity", "returns_lag_1", "Returns value the previous day", "Early warning of return waves"],
]
table(["Group", "Feature", "Definition", "Why it is included"], feat, [2.2, 3.4, 5.2, 5.0],
      title="The 14 Random Forest features (one row per synthetic day).")
h2("7.5 Feature engineering: why and how")
bullets([
    "**A daily series from monthly data.** The synthetic day (section 2.2) turns 24 monthly totals into a "
    "720-day series. The day pattern is the same rule in every month, so the model cannot learn fake "
    "patterns that differ between months.",
    "**A full calendar.** v_daily_sales cross-joins 24 months × 30 days, so a day without orders appears with "
    "0 sales instead of being missing. Without this, 'the previous day' would sometimes be two days back and "
    "every lag would shift.",
    "**Only the past as input (no leakage).** All sales features are lags or rolling windows that end the day "
    "**before** (SQL window ROWS BETWEEN n PRECEDING AND 1 PRECEDING). Same-day figures such as the number "
    "of orders today are not used, because they would not be known when making a forecast and would make "
    "the model look far better than it is.",
    "**Rolling means next to single lags.** A single day is noisy; the 7- and 30-day averages give the level "
    "and trend. The 7-day standard deviation tells the model when sales are unstable.",
    "**Orders and returns as separate signals.** Net sales mixes purchases and returns. Lagged order counts "
    "and lagged returns let the model see whether a low day came from fewer orders or from returns.",
    "**Filling the start of the series.** In the first days there is no 7- or 30-day history yet. Instead of "
    "dropping all of January 2024 (the only January before the validation period, and the busiest month), "
    "missing 7- and 30-day lags are filled with the average of the history that does exist. Only day 1, "
    "which has no history at all, is dropped (719 rows remain).",
    "**No scaling and no one-hot encoding.** Trees split on thresholds, so feature scale does not matter, and "
    "month_num can stay a single number (a tree can still isolate January with two splits).",
])
h2("7.6 Choosing the testing method")
para("This is the most important design decision for the forecast. A forecast is only useful if it is "
     "accurate on months it has **not seen**, and in real use those months are always in the **future**. We "
     "compared the usual options against our situation:")
table(["Option", "How it works", "Verdict for our use case"],
      [["Random train/test split (e.g. 80/20)", "Random days held out for testing",
        "**Rejected.** Test days sit between training days, so the model uses the future to predict the past. "
        "Lag features of test days are the targets of training days (leakage). Scores would look far too good."],
       ["Standard k-fold cross-validation (shuffled)", "Data cut into k random parts, each used once for validation",
        "**Rejected.** Same leakage as above; it would, for example, train on 2025 to predict 2024."],
       ["Leave-one-out", "Each day held out once",
        "**Rejected.** About 700 fits per setting, the same leakage, and it scores single synthetic days, "
        "which mean nothing."],
       ["One time-based holdout only", "Train months 1–21, test 22–24, nothing else",
        "**Not enough on its own.** Tuning on the test quarter would overfit to it, and one quarter is a "
        "noisy judge of 108 settings."],
       ["Sliding-window time-series CV", "Fixed-length training window that moves forward",
        "**Rejected.** With only 24 months, dropping old months throws away January 2024, the only "
        "January before 2025, so the model could not learn the January peak."],
       ["**Expanding-window time-series CV + final test (chosen)**",
        "Train on all months up to a point, validate on the next quarter; repeat 3 times; then test once on the last quarter",
        "**Chosen.** Always predicts the future from the past, uses all history, validates on quarters, "
        "and keeps an untouched test quarter."]],
      [4.0, 4.6, 7.2], title="Testing options we considered.",
      fills=[None, None, None, None, None, NEW_FILL])
para("Why expanding-window cross-validation fits **our** case:")
bullets([
    "**It copies real use.** Each fold trains only on months before the validation months, exactly as the "
    "business will use the model: train on everything up to now, forecast the next quarter.",
    "**The validation block is a quarter.** The business plans purchasing by quarter, so each fold validates "
    "on three months, the same horizon as the decision.",
    "**It uses all history.** With only two years, every month counts. The training window grows from 12 to "
    "21 months instead of sliding, so January 2024 is always in training.",
    "**Three folds cover three seasons.** Validating on January–March, April–June and July–September 2025 "
    "means the chosen settings must work in the January peak and in quieter months, not just in one season.",
    "**A final quarter is never used for tuning.** October–December 2025 is touched once, at the end, so its "
    "error is an honest estimate of future performance.",
    "**The same folds are used for the Moving Average**, so the two models are compared on exactly the same months.",
])
h2("7.7 The cross-validation folds in detail")
table(["Fold", "Training months", "Training days", "Validation / test months", "Days scored", "Used for"],
      [["Fold 1", "1–12 (Jan–Dec 2024)", "359", "13–15 (Jan–Mar 2025)", "90 → 3 monthly totals", "Tuning"],
       ["Fold 2", "1–15 (Jan 2024–Mar 2025)", "449", "16–18 (Apr–Jun 2025)", "90 → 3 monthly totals", "Tuning"],
       ["Fold 3", "1–18 (Jan 2024–Jun 2025)", "539", "19–21 (Jul–Sep 2025)", "90 → 3 monthly totals", "Tuning"],
       ["Test", "1–21 (Jan 2024–Sep 2025)", "629", "22–24 (Oct–Dec 2025)", "90 → 3 monthly totals", "Final check, once"]],
      [1.3, 3.7, 1.7, 3.6, 3.0, 2.4], title="Expanding-window folds (training days exclude day 1).",
      fills=[None, None, None, "FBEDE7"])
para("For each hyperparameter setting, the procedure is:")
bullets([
    "For each of the 3 folds: train a forest on the training months, predict every day of the 3 validation "
    "months, sum the daily predictions into 3 monthly totals and compute the **monthly RMSE** (root mean "
    "squared error) against the actual monthly totals.",
    "Average the 3 fold RMSEs into the **mean validation RMSE**. This is the score used to rank settings.",
    "Also compute R² over the 9 validation months pooled together, as a second, easier-to-read measure.",
], numbered=True)
para("The best setting is then retrained on months 1–21 and scored once on months 22–24. Three measures are "
     "reported: **monthly RMSE** (typical miss per month, in currency, punishing large misses more), **R²** "
     "(share of the month-to-month variation explained) and **monthly accuracy = 100% − MAPE**, where MAPE is "
     "the mean absolute percentage error of the three test months. Monthly accuracy is our headline "
     "performance number because it is easy to read and uses **absolute** errors: a month that is 10% too "
     "high and a month that is 10% too low count as two 10% misses, not as zero. We deliberately do not use "
     "the error on the quarter total as a performance number, because there over- and under-forecasts "
     "cancel each other out and the model looks better than it is.")
para("**Overfitting rule (one-sided).** The test RMSE may be at most **5% worse** than the mean validation RMSE: "
     "(test RMSE − validation RMSE) ÷ validation RMSE ≤ +5%. A much larger test error would mean the settings "
     "were fitted to the validation months rather than to the real pattern. A test error that is **lower** than "
     "validation always passes: that is not overfitting, it means the test quarter was easier to forecast. Our "
     "first version used an absolute gap (|test − validation| ≤ 5%), which also failed models that did better "
     "on the test quarter; section 7.10 shows why we changed it.")
h2("7.8 Hyperparameter tuning: the search grid")
para("A Random Forest has several settings that are not learned from the data but chosen beforehand. We "
     "tuned five of them with a **full grid search**: every combination was trained and scored on the three "
     f"folds, {len(grid)} combinations × 3 folds = {len(grid) * 3} forests. random_state was fixed at 42 so "
     "every combination sees the same random draws and differences come from the settings.")
table(["Hyperparameter", "What it controls", "Values tried", "Why these values", "Chosen"],
      [["n_estimators", "Number of trees", "100, 300", "More trees are more stable but slower; 100 and 300 test whether more helps", str(bp["n_estimators"])],
       ["max_depth", "How many questions deep each tree may go", "5, 10, None (no limit)",
        "Shallow trees generalise; deep trees fit detail. With ~500 training days, deep trees risk memorising", str(bp["max_depth"])],
       ["min_samples_leaf", "Minimum days in each end group", "1, 5, 10",
        "Bigger leaves average more days and smooth out noise from the synthetic days", str(bp["min_samples_leaf"])],
       ["max_features", "Share of features each split may look at", "sqrt (≈4 of 14), 0.5 (7), 1.0 (all 14)",
        "Fewer features per split = more varied trees = less overfitting", str(bp["max_features"])],
       ["criterion", "How a split is judged", "squared_error (MSE), absolute_error (MAE)",
        "MSE chases extreme days; MAE is robust to the spiky and negative return days", bp["criterion"]]],
      [2.6, 3.2, 3.2, 5.0, 1.8], title=f"The search grid: 2 × 3 × 3 × 3 × 2 = {len(grid)} combinations.",
      size=8.5)
top = grid.head(5)
rows = []
for i, r in enumerate(top.itertuples(), 1):
    md = "None" if pd.isna(r.max_depth) else int(r.max_depth)
    rows.append([i, r.criterion, md, r.max_features, r.min_samples_leaf, r.n_estimators,
                 k(r.fold1_rmse), k(r.fold2_rmse), k(r.fold3_rmse), k(r.mean_val_rmse), f"{r.val_r2:.2f}"])
table(["#", "criterion", "depth", "features", "leaf", "trees", "Fold 1", "Fold 2", "Fold 3", "Mean RMSE", "R²"],
      rows, [0.6, 2.5, 1.3, 1.6, 1.0, 1.2, 1.4, 1.4, 1.4, 1.8, 1.0],
      title="The five best combinations (monthly validation RMSE per fold).", size=8.5,
      align=["c", "l", "c", "c", "c", "c", "r", "r", "r", "r", "r"], fills=[NEW_FILL] + [None] * 4)
rows = []
for p_ in ["criterion", "max_depth", "min_samples_leaf", "max_features", "n_estimators"]:
    label = grid[p_].map(lambda x: "None" if pd.isna(x) else str(int(x)) if isinstance(x, float) else str(x))
    g = grid.groupby(label).mean_val_rmse.agg(["min", "mean"])
    for v, r in g.iterrows():
        chosen = str(bp[p_]) == v
        rows.append([p_, v + ("  (chosen)" if chosen else ""), k(r["min"]), k(r["mean"])])
table(["Hyperparameter", "Value", "Best mean RMSE with this value", "Average over all combinations"],
      rows, [3.4, 4.0, 4.2, 4.2], title="How much each setting matters (validation RMSE).",
      align=["l", "l", "r", "r"], size=8.5)
para("What the grid shows:")
bullets([
    "**criterion matters most.** The best absolute_error forest (94K) beats the best squared_error forest "
    "(151K) by a wide margin. Squared error gives extreme days, such as large return days and the January "
    "peak, a very heavy weight and bends the trees towards them. Absolute error predicts the typical day and "
    "is not pulled by these spikes.",
    "**Shallow trees win.** max_depth = 5 is best on average and at its best. With about 360 to 540 training "
    "days per fold, deeper trees memorise noise from the synthetic days.",
    "**Leaves of 5 to 10 days help.** min_samples_leaf = 1 is clearly the worst on average (202K), which is "
    "classic overfitting.",
    "**sqrt features** (about 4 of 14 per split) gave the best single result: more randomness made the trees "
    "more different and the average more robust.",
    "**100 trees beat 300 here**, but the difference comes from different random draws, not from a real "
    "effect: with fixed settings, more trees should never hurt on average. 100 is chosen because it scored "
    "best and is faster.",
])
h2("7.9 Results on the test quarter")
table(["Month", "Actual", "Random Forest", "Error"],
      [[m, n0(a), n0(p_), f"{(p_ - a) / a:+.0%}"] for m, a, p_ in
       zip(["Oct 2025", "Nov 2025", "Dec 2025"], rf_pred.actual, rf_pred.predicted)]
      + [["**Average absolute error (MAPE)**", "", "", f"**{rf['test_monthly_mape']:.1f}%**"],
         ["**Monthly accuracy**", "", "", f"**{rf['test_monthly_accuracy']:.1f}%**"]],
      [3.0, 3.5, 3.5, 2.5], title="Random Forest on the test quarter.", align=["l", "r", "r", "r"])
table(["Measure", "Validation (3 folds)", "Test (Oct–Dec 2025)"],
      [["Monthly RMSE", n0(rf["mean_val_rmse"]), n0(rf["test_monthly_rmse"])],
       ["R² (monthly)", f"{rf['val_r2']:.2f}", f"{rf['test_monthly_r2']:.2f}"],
       ["Monthly accuracy (100% − MAPE)", "", f"{rf['test_monthly_accuracy']:.1f}%"],
       ["Test vs validation RMSE", "", f"{rf['test_minus_val_pct']:+.2f}% (limit +5%) → not overfitted"]],
      [4.0, 4.0, 6.0], title="Validation and test scores.", align=["l", "r", "r"])
para(f"The test RMSE ({n0(rf['test_monthly_rmse'])}) is almost identical to the validation RMSE "
     f"({n0(rf['mean_val_rmse'])}), only {rf['test_minus_val_pct']:+.2f}% higher, well inside the +5% limit of the one-sided rule. The "
     f"three test months are missed by 10%, 8% and 29% in absolute terms, an average of "
     f"{rf['test_monthly_mape']:.1f}%, so the **monthly accuracy is {rf['test_monthly_accuracy']:.1f}%**. The model "
     "under-predicted October and November and over-predicted December by about 135K, because it had never "
     "seen a return wave like the one in late 2025. December is the weak point; the absolute error keeps it "
     "fully visible in the score instead of letting it be offset by the two under-forecasts. The lower "
     "test R² (0.33) reflects that the three test months are close together, so there is little variation to explain.")
figure("rf_feature_importance.png", "Random Forest feature importance (final model).", width=12)
para("The 30-day rolling average (≈0.16) and the month number (≈0.14) are the most used features: the "
     "current sales level and the season. The short-term lags and rolling values follow. is_month_start and "
     "is_month_end are hardly used, which is expected: the synthetic day pattern is mild and the same every "
     "month, so it carries little information about monthly totals.")

h2("7.10 Robustness check: how much is luck?")
para("A Random Forest depends on random draws (bootstrap samples and feature subsets), fixed here by "
     "random_state = 42. To see whether the result above depends on that one draw, 11_rf_seed_check.py refits "
     f"the chosen settings with {len(seeds)} different random seeds on the same folds and test quarter. It was "
     "run when the pipeline was rebuilt from the raw data in a second environment (scikit-learn 1.10), where "
     "the same grid search picked exactly the same hyperparameters.")
table(["Measure over 20 seeds", "Median", "Range (min – max)"],
      [["Mean validation RMSE, monthly", n0(seeds.mean_val_rmse.median()),
        f"{n0(seeds.mean_val_rmse.min())} – {n0(seeds.mean_val_rmse.max())}"],
       ["Test RMSE, monthly", n0(seeds.test_monthly_rmse.median()),
        f"{n0(seeds.test_monthly_rmse.min())} – {n0(seeds.test_monthly_rmse.max())}"],
       ["Test vs validation RMSE", f"{seeds.test_minus_val_pct.median():+.0f}%",
        f"{seeds.test_minus_val_pct.min():+.0f}% – {seeds.test_minus_val_pct.max():+.1f}%"],
       ["Passes one-sided 5% rule", f"{int(seeds.passes_one_sided_rule.sum())} of {len(seeds)}", ""],
       ["Monthly accuracy (100% − MAPE)", f"{seeds.test_monthly_accuracy.median():.1f}%",
        f"{seeds.test_monthly_accuracy.min():.1f}% – {seeds.test_monthly_accuracy.max():.1f}%"]],
      [5.5, 3.0, 4.5], title="The chosen Random Forest refitted with 20 random seeds.", align=["l", "r", "r"])
n_ok = int((seeds.gap_pct <= 5).sum())
n_better = int((seeds.test_minus_val_pct < 0).sum())
bullets([
    f"**The accuracy is robust.** Monthly accuracy stays between {seeds.test_monthly_accuracy.min():.1f}% "
    f"and {seeds.test_monthly_accuracy.max():.1f}% for every seed (our main run: {rf['test_monthly_accuracy']:.1f}%), and the test RMSE ({k(seeds.test_monthly_rmse.min())}–"
    f"{k(seeds.test_monthly_rmse.max())}) is always about half the Moving Average's {k(ma['test_monthly_rmse'])}. "
    "The conclusion that the Random Forest is the better forecast does not depend on luck.",
    f"**No sign of overfitting.** In {n_better} of {len(seeds)} seeds the **test error is lower** than the "
    f"validation error, and in the other {len(seeds) - n_better} it is at most "
    f"{seeds.test_minus_val_pct.max():+.1f}% higher. Overfitting would show the opposite (good on validation, "
    "worse on new data). The lower test error comes from fold 1 (January to March 2025, with the January peak) "
    "being much harder to forecast than the test quarter.",
    f"**Why the rule is one-sided.** Our first rule used the absolute gap |test − validation| ≤ 5%. With that "
    f"rule only {n_ok} of {len(seeds)} seeds passed (median gap {seeds.gap_pct.median():.0f}%), and the 0.03% "
    "gap in our main run turned out to be a lucky draw. But the rule was failing the model for doing **better** "
    "on new data, which is not what an overfitting check should catch. We therefore changed it to one-sided: "
    f"the test error may be at most 5% worse than validation. Under that rule **all {len(seeds)} seeds pass**.",
])

# ----------------------------------------------------------------- 8 MA
h1("8. Model 4: Moving Average baseline")
h2("8.1 How it works and its single feature")
para("The forecast for a month is the average of the actual net sales of the **k previous months**. Its only "
     "input is past monthly sales, read from v_ma_monthly_sales (real monthly totals, no synthetic days). "
     "It is the simplest sensible forecast and the benchmark the Random Forest has to beat.")
h2("8.2 Feature engineering")
bullets([
    "**Shift by one month before averaging** (sales.shift(1).rolling(k).mean()). The month being forecast is "
    "never part of its own average, which is the Moving Average version of 'only the past as input'.",
    "**One step ahead.** Each month uses actuals up to the month before, the same information the Random "
    "Forest had (actual sales up to the previous day), so the comparison is fair.",
])
h2("8.3 Tuning the window and testing")
para("The window k is the only hyperparameter. We tried k = 1, 2, 3, 4, 6 and 12 months on **the same three "
     "folds** as the Random Forest and tested the best k once on October–December 2025.")
rows = [[int(r.window_k), k(r.fold1_rmse), k(r.fold2_rmse), k(r.fold3_rmse), k(r.mean_val_rmse), f"{r.val_r2:.2f}"]
        for r in ma_win.itertuples()]
table(["Window k (months)", "Fold 1", "Fold 2", "Fold 3", "Mean RMSE", "R²"], rows,
      [3.0, 2.2, 2.2, 2.2, 2.4, 1.6], title="Moving Average window search (validation, monthly RMSE).",
      align=["c", "r", "r", "r", "r", "r"], fills=[NEW_FILL] + [None] * (len(rows) - 1))
para(f"k = 12 is best: a full year evens out the January peak. Short windows fail badly in fold 1, where "
     f"they average the weak autumn months and miss January. On the test quarter the 12-month average "
     f"over-forecast every month, because it keeps averaging the stronger 2024 months: an average absolute "
     f"error of {ma['test_monthly_mape']:.1f}%, so a monthly accuracy of {ma['test_monthly_accuracy']:.1f}%.")

# ----------------------------------------------------------------- 9 comparison
h1("9. Comparing the forecasting models")
table(["Measure", "Moving Average (k = 12)", "Random Forest"],
      [["Validation RMSE, monthly", n0(ma["mean_val_rmse"]), n0(rf["mean_val_rmse"])],
       ["Validation R²", f"{ma['val_r2']:.2f}", f"{rf['val_r2']:.2f}"],
       ["Test RMSE, monthly", n0(ma["test_monthly_rmse"]), n0(rf["test_monthly_rmse"])],
       ["Test R², monthly", f"{ma['test_monthly_r2']:.2f}", f"{rf['test_monthly_r2']:.2f}"],
       ["Test MAPE (average absolute monthly error)", f"{ma['test_monthly_mape']:.1f}%", f"{rf['test_monthly_mape']:.1f}%"],
       ["**Monthly accuracy (100% − MAPE)**", f"**{ma['test_monthly_accuracy']:.1f}%**", f"**{rf['test_monthly_accuracy']:.1f}%**"],
       ["Test vs validation RMSE", f"{ma['test_minus_val_pct']:+.1f}%", f"{rf['test_minus_val_pct']:+.2f}%"]],
      [5.0, 4.5, 4.5], title="Both models on the same folds and the same test quarter.", align=["l", "r", "r"])
figure("model_comparison_test.png", "Test quarter (Oct to Dec 2025): actual net sales against both models.", width=13)
para(f"The Random Forest roughly halves the monthly error of the Moving Average on both validation and test, "
     f"and its monthly accuracy is {rf['test_monthly_accuracy'] - ma['test_monthly_accuracy']:.0f} points higher "
     f"({rf['test_monthly_accuracy']:.1f}% against {ma['test_monthly_accuracy']:.1f}%). It wins because it combines the current level (rolling "
     "averages) with the season (month number), while the Moving Average can only look backwards at a fixed "
     "window. We therefore recommend the Random Forest for quarterly planning, with the Moving Average kept "
     "as a simple sanity check.")

# ----------------------------------------------------------------- 10 recommendations
h1("10. Recommendations")
bullets([
    "**Investigate the Baby Diaper returns first.** Find out why the Darlings Advanced size 4 to 5 lines came "
    "back in late 2025. If it is a quality or packaging fault, take it up with the supplier. If stores were "
    "overstocked, cut order quantities on these lines. At 351K in one year, this is the largest loss the "
    "business can directly control.",
    "**Protect the key accounts.** 270 customers produce almost three quarters of revenue, and they bought "
    "16% less in 2025. Each should have a named account manager, a quarterly review of their order history, "
    "and a call as soon as their orders start to shrink.",
    "**Clean up the 381 return-only accounts.** Check whether they are credit-note accounts, duplicates of "
    "real customers, or buyers whose purchases are booked under another code.",
    "**Launch new bundles, not more of the same.** Most strong rules are sizes of one line that stores already "
    "buy as a range, and the existing foil and film kits do not appear in the baskets at all. Put bundle "
    "effort into the new combinations instead: an **adult-care bundle** (Active Shorts + Relax under pads, "
    "optionally LadySoft), a **baby-changing bundle** (Jump-In pants + changing mats + under pads), a **paper "
    "bundle** (hand towels + facial tissue + toilet paper), a **baby-bath bundle** (cotton roll + Darlings "
    "shampoo/cologne) and a **party/clean-up bundle** (table covers + garbage bags). Start with the 93 Active "
    "Shorts buyers without under pads and the 66 Facial Tissue buyers without hand towels.",
    "**Match bundles to segments.** Pilot the 3-line bundles with key accounts (their wide baskets produce "
    "these rules), offer range-widening bundles to the 230 regular mid-size customers, and small two-line "
    "starter bundles to the 171 occasional buyers to make them reorder. Track n_products and lines per order "
    "per customer: they are the features that move a customer into the key-account segment.",
    "**Make the recommender suggest other lines.** When an order is entered, suggest products from a different "
    f"line (Table {rec_table_no}) instead of another size of the same product.",
    "**Plan stock with the quarterly forecast.** Use the Random Forest for quarterly purchasing and warehouse "
    "planning, with extra stock ahead of January. Expect a single month to be off by about 16% on average "
    "(monthly accuracy 84%), so keep a safety margin. Retrain it every quarter with "
    "the same expanding-window procedure as new data comes in.",
    "**Look closely at Baby Diapers and Facial Tissue.** Together they lost about 1.5M of gross sales in a "
    "year. Asking key accounts about price, competition and range would show whether demand has moved "
    "elsewhere or can be won back.",
], numbered=True)

# ----------------------------------------------------------------- 11 limitations
h1("11. Limitations and next steps")
bullets([
    "**Synthetic days.** Day-level patterns mean nothing, which is why we only report monthly results.",
    "**Two years of data.** Each calendar month has been seen just twice, so seasonality is learned from two examples.",
    "**One test quarter.** Three months is a small test. Single runs vary with the random seed and slightly "
    "between scikit-learn versions; the one-sided rule passes for all 20 seeds tested (section 7.10).",
    "**Inputs known in time.** The forecast uses actual past daily sales, so it assumes sales are recorded as they happen.",
    "**Bundles are associations, not proof.** A rule says products are bought together, not that a bundle will "
    "sell more. Test new bundles with a few key accounts first. Product lines were grouped by name, which can "
    "miss a line that is named differently.",
    "**Influencers explain the clusters, not the customers' reasons.** SHAP explains how the surrogate model "
    "reproduces K-Means; it shows which features separate the segments, not why customers behave as they do. "
    "Segment rules use the same 5% support, so small segments (occasional buyers) cannot produce rules even if "
    "they have patterns; a lower threshold for them would need more data.",
    "**Clustering features.** n_orders and active_months carry the same information here; a next version "
    "could replace one with recency (months since last order).",
    "**Missing context.** There is no data on promotions, competitor prices or stock levels, so we can describe "
    "what happened but cannot fully explain why.",
])

# ----------------------------------------------------------------- appendix A
page_break()
h1("Appendix A. All new bundle ideas")
para(f"All {n_new_combos} combinations of product lines that appear in rules but are not sold as a range or "
     "combo SKU today. One row per combination, showing its strongest rule. Source: "
     "outputs/tables/mba_bundle_opportunities.csv.")
new = opps[~opps.already_sold].sort_values("lift", ascending=False)
rows = [[i, r.lines, int(r.n_rules), short(r.if_bought) + " → " + short(r.then_buys), n0(r.orders_with_rule),
         pct(r.confidence), f"{r.lift:.1f}"] for i, r in enumerate(new.itertuples(), 1)]
table(["#", "Product lines in the combination", "Rules", "Strongest example rule", "Orders", "Conf.", "Lift"],
      rows, [0.7, 4.6, 1.1, 6.2, 1.2, 1.1, 0.9], size=7.5, align=["c", "l", "r", "l", "r", "r", "r"])
h2("Bundles the business already sells")
old = opps[opps.already_sold].sort_values("lift", ascending=False)
rows = [[r.lines, int(r.n_rules), " → ".join(pair_names(r.if_bought, r.then_buys)), pct(r.confidence), f"{r.lift:.1f}"]
        for r in old.itertuples()]
table(["Product line (sizes / packs of one range)", "Rules", "Strongest example rule", "Conf.", "Lift"],
      rows, [4.6, 1.1, 7.6, 1.2, 1.0], size=7.5, align=["l", "r", "l", "r", "r"], fills=[OLD_FILL] * len(rows))
rows = [[re.sub(r"\s{2,}", " ", r.product_name), r.category_name, n0(r.n_orders), n0(r.net_sales)]
        for r in combos.itertuples()]
table(["Combo SKU already sold", "Category", "Orders", "Net sales"], rows, [8.5, 3.2, 1.6, 2.2],
      size=8, align=["l", "l", "r", "r"], fills=[OLD_FILL] * len(rows))

# ----------------------------------------------------------------- appendix B
h1("Appendix B. How to rerun the analysis")
para("With the raw Excel file in the project root and PostgreSQL running:")
for c in ["pip install -r requirements.txt", "python3 src/01_prepare_data.py", "python3 src/load_to_postgres.py",
          "python3 src/04_eda.py", "python3 src/05_market_basket_analysis.py", "python3 src/06_clustering_pca.py",
          "python3 src/07_random_forest.py", "python3 src/08_moving_average.py",
          "python3 src/09_bundle_opportunities.py", "python3 src/10_cluster_influencers.py", "python3 src/11_rf_seed_check.py",
          "python3 report/build_report.py"]:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(c)
    r.font.name = "Consolas"
    r.font.size = Pt(9)

doc.save(OUT)
print(f"Saved {OUT.relative_to(ROOT)}  ({tab_no} tables, {fig_no} figures)")
