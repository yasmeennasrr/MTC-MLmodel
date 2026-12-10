"""
Shared chart style for every figure, so the outputs, report and slides look consistent.
Green = main series, grey = context/comparison, coral = problems (returns, losses).
"""

import matplotlib.pyplot as plt
from cycler import cycler
from matplotlib.ticker import FuncFormatter

GREEN = "#1F5C4A"
GREEN_LIGHT = "#8DB8A6"
CORAL = "#D9603B"
MUSTARD = "#C9A227"
GREY = "#B4BBB8"
INK = "#1A1A1A"
MUTED = "#5F6B66"

SEGMENT_COLORS = {
    "Key accounts": GREEN,
    "Regular mid-size customers": GREEN_LIGHT,
    "Occasional small buyers": MUSTARD,
    "Return/credit-only accounts": CORAL,
}


def apply():
    plt.rcParams.update({
        "font.family": "Arial",
        "font.size": 11,
        "text.color": INK,
        "axes.labelcolor": MUTED,
        "axes.edgecolor": GREY,
        "axes.titlesize": 13,
        "axes.titleweight": "bold",
        "axes.titlelocation": "left",
        "axes.spines.top": False,
        "axes.spines.right": False,
        "axes.grid": True,
        "axes.grid.axis": "y",
        "grid.color": "#E3E7E5",
        "axes.axisbelow": True,
        "axes.prop_cycle": cycler(color=[GREEN, GREY, CORAL, GREEN_LIGHT, MUSTARD]),
        "xtick.color": MUTED,
        "ytick.color": MUTED,
        "legend.frameon": False,
        "figure.dpi": 100,
        "savefig.dpi": 200,
        "savefig.bbox": "tight",
    })


# y-axis in thousands, e.g. 750K
thousands = FuncFormatter(lambda v, _: f"{v / 1000:,.0f}K")
