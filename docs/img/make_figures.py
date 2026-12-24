#!/usr/bin/env python3
"""Draws docs/img/*.png from figures.json. Needs matplotlib."""
import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

HERE = Path(__file__).resolve().parent
D = json.loads((HERE / "figures.json").read_text(encoding="utf-8"))

# Palette shared by all repos. OURS = our result; STOCK = baseline.
OURS, OURS_LIGHT, OURS_PALE = "#f47230", "#f9a77e", "#fcd3be"
STOCK, STOCK_DARK = "#8c8c8c", "#555555"
BLUE, SKY, GREEN, PURPLE = "#0072b2", "#56b4e9", "#009e73", "#cc79a7"
INK, MUTED = "#222222", "#666666"

plt.rcParams.update({
    "font.size": 11, "axes.titlesize": 12, "axes.labelsize": 11,
    "axes.edgecolor": "#cccccc", "axes.labelcolor": MUTED, "text.color": INK,
    "xtick.color": MUTED, "ytick.color": INK, "figure.dpi": 150, "savefig.dpi": 150,
    "axes.spines.top": False, "axes.spines.right": False, "axes.spines.left": False,
    "font.family": "DejaVu Sans",
})


def clean(ax, grid="x"):
    ax.grid(axis=grid, color="#e6e6e6", lw=0.8)
    ax.set_axisbelow(True)
    ax.tick_params(length=0)


def finish(fig, name, source, y=-0.06):
    fig.text(0.01, y, source, fontsize=8.5, color=MUTED, ha="left", va="top")
    fig.savefig(HERE / name, bbox_inches="tight", pad_inches=0.2, facecolor="white")
    plt.close(fig)


def lint_first_run():
    d = D["lint_first_run"]
    rows = d["rows"]
    fig, ax = plt.subplots(figsize=(8, 3.9))
    h = 0.36
    for i, (label, before, after) in enumerate(rows):
        for val, dy, col, name in ((before, -h / 2, STOCK, "first rules"), (after, h / 2, OURS, "fixed rules")):
            ax.barh(i + dy, val, h, color=col, label=name if i == 0 else None)
            ax.text(val + 0.8, i + dy, str(val), va="center", fontsize=10, color=INK)
    ax.set_yticks(range(len(rows)), [r[0] for r in rows])
    ax.invert_yaxis()
    ax.set_xlim(0, 76)
    ax.set_xticks([])
    clean(ax, grid="x")
    ax.spines["bottom"].set_visible(False)
    ax.legend(frameon=False, loc="lower right")
    fig.suptitle("First run on real decks: the lint flagged every slide", x=0.01, ha="left", fontsize=13, fontweight="bold")
    finish(fig, "lint-first-run.png", "Trial notes and commit c02b90b, 2026-10-21. Two real decks (not in the repo).", y=0.03)


if __name__ == "__main__":
    lint_first_run()
