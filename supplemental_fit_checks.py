"""Repeat whole-factor fit checks for two supplementary model specifications."""

import json

import numpy as np
import pandas as pd
from scipy.stats import chi2

from analysis import HEALTH, ROOT, fit_model, health_pca, load_source, prepare
from factor_importance import compare_factors

RESULTS = ROOT / "results"


def main():
    raw = load_source(ROOT / "data" / "2022.zip")
    data, _, _ = prepare(raw)
    pca, correlation = health_pca(data)
    summary = json.loads((RESULTS / "summary.json").read_text())
    if len(data) != summary["analysis_rows"] or not pca["use_index"]:
        raise RuntimeError("Supplementary models must use the primary complete-case sample and index.")
    expanded, _, _, asthma = fit_model(data, use_index=True, include_asthma=True)
    asthma_ranking = compare_factors(data, asthma, expanded.variable)
    asthma_ranking.to_csv(RESULTS / "asthma_factor_fit.csv", index=False, float_format="%.6f")

    separate, _, _, split = fit_model(data, use_index=False)
    split_ranking = compare_factors(data, split, separate.variable, combined={"health_block": tuple(HEALTH)})
    split_ranking["factor"] = split_ranking.factor.replace({"health_block": "Three health measures jointly"})
    split_ranking.to_csv(RESULTS / "separate_health_factor_fit.csv", index=False, float_format="%.6f")

    alpha = 0.05
    n = len(data)
    y1 = int(data.short_sleep.sum())
    prevalence = y1 / n
    null_ll = y1 * np.log(prevalence) + (n - y1) * np.log1p(-prevalence)
    full_ll = summary["log_likelihood"]
    df = int(pd.read_csv(RESULTS / "factor_fit_contribution.csv").removed_coefficients.sum())
    lr = 2 * (full_ll - null_ll)
    bartlett_df = pca["bartlett_df"]
    tests = {
        "alpha": alpha, "n": n,
        "bartlett": {
            "variables": len(HEALTH), "det_correlation": float(np.linalg.det(correlation)),
            "statistic": pca["bartlett_chi2"], "df": bartlett_df,
            "critical": float(chi2.ppf(1 - alpha, bartlett_df)),
            "p_less_than": 0.001,
        },
        "overall_logit": {
            "null_log_likelihood": float(null_ll), "full_log_likelihood": full_ll,
            "statistic": float(lr), "df": df, "critical": float(chi2.ppf(1 - alpha, df)),
            "p_less_than": 0.001,
        },
    }
    assert chi2.sf(tests["bartlett"]["statistic"], bartlett_df) < 0.001
    assert chi2.sf(lr, df) < 0.001
    (RESULTS / "hypothesis_tests.json").write_text(json.dumps(tests, indent=2) + "\n")
    for name, frame in (("Asthma model", asthma_ranking), ("Separate measures model", split_ranking)):
        print(name, flush=True)
        print(frame[["factor", "removed_coefficients", "log_likelihood_loss"]].to_string(index=False), flush=True)


if __name__ == "__main__":
    main()
