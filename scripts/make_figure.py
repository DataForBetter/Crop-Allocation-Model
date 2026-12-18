"""Builds the case-study figure. Two panels: the trap zone, and the mechanism."""

import json, sys
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle

INK, INK2, MUTED = "#1c1917", "#57534e", "#a8a29e"
CORN, SOY, GRID = "#b45309", "#0f766e", "#e7e5e4"
SURFACE = "#ffffff"

plt.rcParams.update({
    "font.family": "DejaVu Sans", "font.size": 10,
    "axes.edgecolor": MUTED, "axes.labelcolor": INK2, "text.color": INK,
    "xtick.color": INK2, "ytick.color": INK2,
    "axes.spines.top": False, "axes.spines.right": False,
    "figure.facecolor": SURFACE, "axes.facecolor": SURFACE,
})


def panel_trap(ax, m):
    """Corn's gross-margin lead against what is left after overhead."""
    lim = 260
    # the trap zone is exactly the fourth quadrant: corn ahead on gross margin,
    # behind once overhead is charged. Verified: all 43 flips sit here, nothing else does.
    ax.add_patch(Rectangle((0, -lim), lim, lim,
                           facecolor="#fef3c7", edgecolor="none", zorder=0))
    ax.axhline(0, color=MUTED, lw=1, zorder=1)
    ax.axvline(0, color=MUTED, lw=1, zorder=1)

    keep = m[(m.corn_lead.between(-lim, lim))]
    after = keep.corn_lead - keep.corn_extra_overhead
    ok, flip = ~keep.flips, keep.flips
    ax.scatter(keep.corn_lead[ok], after[ok], s=26, c="none", edgecolors=MUTED,
               linewidths=1.1, zorder=3, label="Both measures agree")
    ax.scatter(keep.corn_lead[flip], after[flip], s=34, c=SOY, edgecolors=SURFACE,
               linewidths=1.2, zorder=4, label="Gross margin says corn, full cost says soybeans")

    ax.set_xlim(-lim, lim); ax.set_ylim(-lim, lim)
    ax.set_xlabel("Corn's lead on gross margin  ($/acre)")
    ax.set_ylabel("Corn's lead after overhead  ($/acre)")
    ax.set_title("43 of 203 region-years fall in the trap zone",
                 loc="left", fontsize=12, color=INK, pad=12)
    ax.annotate("corn looks better,\nis actually worse", xy=(118, -72),
                fontsize=9, color="#92400e", ha="center", zorder=5)
    ax.legend(frameon=False, loc="upper left", fontsize=8.5, handletextpad=0.4,
              borderaxespad=0.2, labelcolor=INK2)
    ax.grid(axis="both", color=GRID, lw=0.8, zorder=0)
    ax.set_axisbelow(True)


def panel_mech(ax, k):
    """Why. Corn's advantage, step by step."""
    mech = k["finding_3_mechanism"]
    rev = mech["corn_revenue_advantage"]
    opx = mech["corn_extra_operating_cost"]
    gm = mech["corn_gross_margin_advantage"]
    ovh = mech["corn_extra_overhead"]
    left = mech["corn_advantage_after_overhead"]

    # (label, bottom, height, colour, is_total)
    steps = [
        ("Revenue\nadvantage", 0, rev, CORN, True),
        ("Extra operating\ncost", gm, opx, MUTED, False),
        ("Gross margin\nadvantage", 0, gm, CORN, True),
        ("Extra\noverhead", left, ovh, MUTED, False),
        ("What is\nactually left", 0, left, SOY, True),
    ]
    for i in range(len(steps) - 1):
        top = steps[i][1] + steps[i][2]
        nxt = steps[i + 1][1] + steps[i + 1][2]
        y = top if i % 2 == 0 else nxt
        ax.plot([i + 0.29, i + 0.71], [y, y], color=MUTED, lw=1,
                ls=(0, (3, 3)), zorder=2)

    for i, (lab, bot, h, col, total) in enumerate(steps):
        ax.bar(i, h, bottom=bot, width=0.58, color=col, edgecolor=SURFACE,
               linewidth=2, zorder=3, alpha=1 if total else 0.55)
        y = bot + h + 9
        ax.text(i, y, f"${h:,.0f}", ha="center", va="bottom", fontsize=10.5,
                color=INK if total else INK2,
                fontweight="bold" if total else "normal", zorder=4)

    ax.set_xticks(range(len(steps)))
    ax.set_xticklabels([s[0] for s in steps], fontsize=8.5, color=INK2)
    ax.set_ylim(0, rev * 1.22)
    ax.set_ylabel("Corn minus soybeans  ($/acre)")
    ax.set_title("Half of what survives goes to capital and land",
                 loc="left", fontsize=12, color=INK, pad=12)
    ax.grid(axis="y", color=GRID, lw=0.8, zorder=0)
    ax.set_axisbelow(True)
    ax.tick_params(axis="x", length=0)
    ax.text(0.99, 0.96, f"US total, {mech['years']} average", transform=ax.transAxes,
            ha="right", va="top", fontsize=8.5, color=MUTED)


def main(paired_csv, key_json, out_png):
    m = pd.read_csv(paired_csv)
    k = json.load(open(key_json))
    fig, axes = plt.subplots(1, 2, figsize=(13.2, 5.6))
    panel_trap(axes[0], m)
    panel_mech(axes[1], k)
    fig.tight_layout(pad=2.2, w_pad=4)
    fig.savefig(out_png, dpi=150, facecolor=SURFACE)
    print("wrote", out_png)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2], sys.argv[3])
