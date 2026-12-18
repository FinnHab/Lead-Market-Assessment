"""
Fig. 6: integrated comparison of the five focal processing nodes along
scale, affordability and domestic market autonomy (DMA).

Reads the min-max normalised scores directly from the index scripts
(02_scale_index.py, 04_affordability_index.py, 07_dma_index.py), so the
figure always matches the index outputs.

Run from the scripts/ directory:
    python 10_fig6_integrated_comparison.py
Writes ../outputs/fig6_integrated_comparison.{pdf,svg,png}.
"""
import importlib.util
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

HERE = os.path.dirname(os.path.abspath(__file__))


def load(name):
    spec = importlib.util.spec_from_file_location(name, os.path.join(HERE, f"{name}.py"))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


scale = load("02_scale_index")
afford = load("04_affordability_index")
dma = load("07_dma_index")

# node key: (display label, colour, label in 02, label in 04, label in 07)
NODES = [
    ("meat", "Meat processing", "#8B3A3A",
     "C101 – Meat & Meat Products (NACE 10.1)", "C101 – Meat Processing", "Meat & Meat Products"),
    ("dairy", "Dairy manufacture", "#3D6B8A",
     "C105 – Dairy (NACE 10.5)", "C105 – Dairy Processing", "Dairy"),
    ("feed", "Prepared animal feeds\nmanufacture", "#7B6440",
     "C109 – ICF (NACE 10.9)", "C109 – Animal Feed (ICF)", "Prepared Animal Feeds"),
    ("oils", "Manufacture of\noils and fats", "#7E6B98",
     "C104 – Oils & Fats (NACE 10.4)", "C104 – Oils & Fats", "Oilseed Oils"),
    ("grain", "Grain milling and\nstarch production", "#4E7A3A",
     "C106 – Grain+Starch (1061+1062)", "C106 – Grain Mill & Starch", "Grain-Mill and Bakery Products"),
]


def score_scale(label):
    i = [l for l, _ in scale.CALC_NODES].index(label)
    return scale.mm_scores[i]


def score_afford(label):
    i = [d[0] for d in afford.DATA].index(label)
    return afford.mm_scores[i]


def score_dma(label):
    i = [r[0] for r in dma.RAW].index(label)
    return dma.dma_mm[i]


ROWS = [(lab, col, score_scale(s), score_afford(a), score_dma(d))
        for _, lab, col, s, a, d in NODES]
ROWS.sort(key=lambda r: -r[2])          # ordered by scale

TITLES = ["Scale", "Affordability", "Autonomy"]
BG, INK, MUTED = "#FAFAF8", "#2B2B2B", "#6B6B6B"

plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 7.5,
                     "axes.linewidth": 0.6, "svg.fonttype": "none", "pdf.fonttype": 42})


def main():
    fig = plt.figure(figsize=(7.1, 2.7), facecolor=BG)
    gs = fig.add_gridspec(1, 3, left=0.20, right=0.985, top=0.86, bottom=0.16, wspace=0.12)
    n = len(ROWS)
    ys = list(range(n - 1, -1, -1))
    for j, title in enumerate(TITLES):
        ax = fig.add_subplot(gs[0, j])
        ax.set_facecolor(BG)
        for x in (0.2, 0.4, 0.6, 0.8, 1.0):
            ax.axvline(x, color="#E4E2DD", lw=0.6, zorder=0)
        for y, (lab, col, *scores) in zip(ys, ROWS):
            v = scores[j]
            ax.plot([0, v], [y, y], color=col, lw=1.6, solid_capstyle="round", zorder=3, clip_on=False)
            ax.scatter([v], [y], s=40, color=col, edgecolor=BG, linewidth=1.0, zorder=4, clip_on=False)
        ax.set_xlim(-0.05, 1.04)
        ax.set_xticks([0, 0.2, 0.4, 0.6, 0.8, 1.0])
        ax.set_xticklabels(["0", "0.2", "0.4", "0.6", "0.8", "1"], fontsize=6.5, color=MUTED)
        ax.tick_params(axis="x", length=2, width=0.5, colors=MUTED)
        for sp in ["top", "right", "left"]:
            ax.spines[sp].set_visible(False)
        ax.spines["bottom"].set_color("#BBBBBB")
        ax.set_ylim(-0.6, n - 0.4)
        ax.set_yticks(ys)
        ax.set_yticklabels([r[0] for r in ROWS] if j == 0 else [], fontsize=7, color=INK)
        ax.tick_params(axis="y", length=0)
        ax.set_title(title, fontsize=8, fontweight="bold", color=INK, pad=6)
        ax.set_xlabel("Normalised score", fontsize=6.5, color=MUTED, labelpad=2)
    out = os.path.join(HERE, "..", "outputs", "fig6_integrated_comparison")
    for ext in ("pdf", "svg", "png"):
        fig.savefig(f"{out}.{ext}", dpi=300, facecolor=BG)
    plt.close(fig)
    print(f"Saved -> {out}.pdf/.svg/.png")
    print(f"{'Node':<40} {'Scale':>6} {'Afford':>7} {'DMA':>6}")
    for lab, _, s, a, d in ROWS:
        print(f"  {lab.replace(chr(10), ' '):<38} {s:>6.3f} {a:>7.3f} {d:>6.3f}")


if __name__ == "__main__":
    main()
