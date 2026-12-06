"""Report model-based contrast intervals and held-out ROC discrimination."""

import json

import numpy as np
import pandas as pd
from scipy.special import expit
from scipy.stats import norm
from sklearn.metrics import roc_auc_score, roc_curve
from sklearn.model_selection import train_test_split

from analysis import HEALTH, ROOT, fit_model, health_pca, load_source, prepare

RESULTS = ROOT / "results"
SEED = 2022


def design_row(names, values):
    encoded = []
    for term in names:
        if term == "Intercept":
            encoded.append(1.0)
        elif term.startswith("C("):
            field, level = term[2:-1].split(")[T.", 1)
            encoded.append(float(values[field] == level))
        else:
            encoded.append(float(values[term]))
    return np.array(encoded)


def probability_intervals(contrasts, reference, model):
    covariance = model.cov_params().to_numpy()
    beta = model.params.to_numpy()
    z_critical = norm.ppf(0.975)
    rows = []
    for row in contrasts.itertuples():
        profiles = [reference | {row.variable: value} for value in (row.baseline, row.comparison)]
        x0, x1 = (design_row(model.model.exog_names, profile) for profile in profiles)
        p0, p1 = expit(np.stack([x0, x1]) @ beta)
        np.testing.assert_allclose([p0, p1], [row.baseline_probability, row.comparison_probability],
                                   rtol=0, atol=1e-12)
        gradient = 100 * (p1 * (1 - p1) * x1 - p0 * (1 - p0) * x0)
        standard_error = np.sqrt(gradient @ covariance @ gradient)
        half_width = z_critical * standard_error
        rows.append({
            "factor": row.factor, "variable": row.variable, "baseline": row.baseline,
            "comparison": row.comparison, "difference_pp": row.difference_pp,
            "se_pp": standard_error, "ci95_lower_pp": row.difference_pp - half_width,
            "ci95_upper_pp": row.difference_pp + half_width,
        })
    return pd.DataFrame(rows)


def held_out_roc(data):
    train, test = train_test_split(data, test_size=0.2, stratify=data.short_sleep, random_state=SEED)
    train, test = train.copy(), test.copy()
    pca, _ = health_pca(train)
    if not pca["use_index"]:
        raise RuntimeError("Training data did not support the primary model's PC1 score.")
    weights = pd.Series(pca["pc1_weights"])
    test["health_pc"] = ((test[HEALTH] - train[HEALTH].mean()) / train[HEALTH].std(ddof=1)) @ weights
    _, _, _, model = fit_model(train, use_index=True)
    scores = model.predict(test)
    auc = roc_auc_score(test.short_sleep, scores)
    fpr, tpr, _ = roc_curve(test.short_sleep, scores)
    return {"roc_auc": float(auc), "train_rows": len(train), "test_rows": len(test),
            "test_short_sleep_n": int(test.short_sleep.sum()), "seed": SEED}, pd.DataFrame({
                "false_positive_rate": fpr, "true_positive_rate": tpr,
            })


if __name__ == "__main__":
    raw = load_source(ROOT / "data" / "2022.zip")
    data, _, _ = prepare(raw)
    pca, _ = health_pca(data)
    contrasts, _, reference, model = fit_model(data, pca["use_index"])
    published = json.loads((RESULTS / "summary.json").read_text())
    np.testing.assert_allclose(model.llf, published["log_likelihood"], rtol=0, atol=1e-5)
    assert len(data) == published["analysis_rows"]
    intervals = probability_intervals(contrasts, reference, model)
    metrics, roc = held_out_roc(data)
    intervals.to_csv(RESULTS / "adjusted_contrasts_ci.csv", index=False, float_format="%.6f")
    roc.to_csv(RESULTS / "held_out_roc.csv", index=False, float_format="%.8f")
    (RESULTS / "model_checks.json").write_text(json.dumps(metrics, indent=2) + "\n")
    print(intervals.to_string(index=False))
    print(metrics)
