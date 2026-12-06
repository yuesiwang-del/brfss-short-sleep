"""Compare each full factor's contribution to the primary model's fit."""

import json

import numpy as np
import pandas as pd
import statsmodels.api as sm

from analysis import BAR_BLUE, BAR_YELLOW, NAMES, ROOT, fit_model, health_pca, load_source, prepare
import matplotlib.pyplot as plt


def compare_factors(data, full_model, factors, combined=None):
    names = full_model.model.exog_names
    rows = []
    groups = {key: (key,) for key in factors}
    groups.update(combined or {})
    for key, members in groups.items():
        keep = np.array([not any(name == member or name.startswith(f"C({member})[")
                                 for member in members) for name in names])
        removed = int((~keep).sum())
        if not removed:
            raise RuntimeError(f"No model coefficients found for {key}.")
        reduced = sm.Logit(data.short_sleep, full_model.model.exog[:, keep]).fit(
            start_params=full_model.params.to_numpy()[keep], disp=False
        )
        if not reduced.mle_retvals["converged"] or not np.isfinite(reduced.llf):
            raise RuntimeError(f"Reduced model did not converge without {key}.")
        if reduced.nobs != full_model.nobs:
            raise RuntimeError(f"Sample differs after omitting {key}.")
        likelihood_loss = full_model.llf - reduced.llf
        rows.append({
            "factor": NAMES.get(key, key), "variable": key,
            "removed_coefficients": removed,
            "full_log_likelihood": full_model.llf,
            "reduced_log_likelihood": reduced.llf,
            "log_likelihood_loss": likelihood_loss,
        })
    return pd.DataFrame(rows).sort_values("log_likelihood_loss", ascending=False)


def plot_ranking(ranking, destination):
    figure, axes = plt.subplots(figsize=(10, 5.3))
    values = ranking.log_likelihood_loss
    colors = [BAR_BLUE if index % 2 == 0 else BAR_YELLOW for index in range(len(ranking))]
    bars = axes.barh(ranking.factor, values, color=colors)
    axes.bar_label(bars, labels=[f"{value:,.1f}" for value in values], padding=5)
    axes.invert_yaxis()
    axes.set_xlim(0, values.max() * 1.17)
    axes.set_xlabel("Drop in log-likelihood when the whole factor is removed")
    axes.spines[["top", "right", "left"]].set_visible(False)
    axes.tick_params(axis="y", length=0)
    figure.tight_layout()
    figure.savefig(destination / "factor_fit_contribution.png", dpi=180)
    plt.close(figure)


if __name__ == "__main__":
    raw = load_source(ROOT / "data" / "2022.zip")
    data, _, _ = prepare(raw)
    pca, _ = health_pca(data)
    contrasts, _, _, full = fit_model(data, pca["use_index"])
    recorded = json.loads((ROOT / "results" / "summary.json").read_text())
    if full.nobs != recorded["analysis_rows"] or not np.isclose(
            full.llf, recorded["log_likelihood"], rtol=0, atol=1e-5):
        raise RuntimeError("Full model differs from the published primary fit.")
    ranking = compare_factors(data, full, contrasts.variable)
    if len(ranking) != 11 or (ranking.log_likelihood_loss < -1e-5).any():
        raise RuntimeError("Invalid primary factor comparisons.")
    ranking.to_csv(ROOT / "results" / "factor_fit_contribution.csv", index=False, float_format="%.6f")
    plot_ranking(ranking, ROOT / "results")
    print(ranking[["factor", "removed_coefficients", "log_likelihood_loss"]].to_string(index=False))
