"""Expand the existing model's comparisons without fitting it again."""

import json

import numpy as np
import pandas as pd
from scipy.special import expit
import matplotlib.pyplot as plt

from analysis import BAR_BLUE, BAR_YELLOW, CATEGORIES, ROOT

RESULTS = ROOT / "results"


def expand():
    original = pd.read_csv(RESULTS / "adjusted_contrasts.csv")
    summary = json.loads((RESULTS / "summary.json").read_text())
    profile = summary["reference_profile"]
    coefficients = pd.read_csv(RESULTS / "model_coefficients.csv", index_col=0).coefficient
    categories = {"children": ["0", "1", "2", "3+"], **CATEGORIES}

    def probability(values):
        eta = coefficients.at["Intercept"]
        for term, beta in coefficients.drop("Intercept").items():
            if term.startswith("C("):
                field, _, level = term[2:].partition(")[T.")
                eta += beta * (values[field] == level[:-1])
            else:
                eta += beta * float(values[term])
        return expit(eta)

    rows = []
    for item in original.itertuples():
        key = item.variable
        levels = categories.get(key, [item.baseline, item.comparison])
        baseline = probability(profile | {key: item.baseline})
        for level in levels:
            estimate = probability(profile | {key: level})
            rows.append({
                "variable": key, "factor": item.factor,
                "reference": item.baseline, "level": level,
                "probability": estimate, "reference_probability": baseline,
                "difference_pp": 100 * (estimate - baseline),
            })
    expanded = pd.DataFrame(rows)
    paired = original.merge(expanded, left_on=["variable", "comparison"],
                            right_on=["variable", "level"], validate="one_to_one")
    np.testing.assert_allclose(paired.difference_pp_x, paired.difference_pp_y, atol=0.0002)
    return expanded


def plot(expanded):
    panels = list(expanded.groupby("variable", sort=False))
    limits = np.ceil(expanded.difference_pp.abs().max()) + 2
    figure, axes_grid = plt.subplots(4, 3, figsize=(16, 16), sharex=True)
    figure.patch.set_facecolor("#f6f6f0")
    figure.subplots_adjust(left=0.13, right=0.97, bottom=0.058, top=0.875, wspace=1.0, hspace=0.63)
    figure.text(0.075, 0.959, "Adjusted short-sleep comparisons", fontsize=27,
                fontweight="bold", color="#172c35")
    figure.text(0.075, 0.924,
                "Percentage-point difference from the stated reference. Other factors are held fixed.",
                fontsize=13, color="#415566")
    for axes, (key, data) in zip(axes_grid.flat, panels):
        ref = data.reference.iloc[0]
        labels = [f"{level} (ref.)" if level == ref else str(level) for level in data.level]
        if key in {"health_pc", "bmi"}:
            labels = ["P25 (ref.)", "P75"]
            ref = "P25"
        colors = [BAR_BLUE if gap >= 0 else BAR_YELLOW for gap in data.difference_pp]
        bars = axes.barh(range(len(data)), data.difference_pp, color=colors)
        axes.bar_label(bars, labels=[f"{gap:+.2f}" if abs(gap) > 1e-6 else "0.00"
                                    for gap in data.difference_pp], fontsize=8, padding=3)
        axes.axvline(0, color="#687887", linewidth=0.8)
        axes.set(yticks=range(len(data)), yticklabels=labels, xlim=(-limits, limits))
        axes.invert_yaxis()
        axes.set_title(f"{data.factor.iloc[0]}\nReference: {ref}", loc="left", fontsize=11)
        axes.tick_params(axis="both", labelsize=8, length=0, labelbottom=True)
        axes.spines[["top", "right", "left"]].set_visible(False)
        axes.set_facecolor(figure.get_facecolor())
    axes_grid.flat[-1].set_visible(False)
    figure.supxlabel("Difference in model-estimated short-sleep probability (percentage points)", fontsize=12, y=0.022)
    figure.savefig(RESULTS / "expanded_contrasts_preview.png", dpi=150)
    plt.close(figure)


if __name__ == "__main__":
    rates = expand()
    rates.to_csv(RESULTS / "expanded_contrasts_preview.csv", index=False, float_format="%.6f")
    plot(rates)
