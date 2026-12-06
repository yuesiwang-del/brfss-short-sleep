"""Reproduce the unweighted 2022 BRFSS short-sleep analysis."""

import argparse
import json
import shutil
import tempfile
from pathlib import Path
from urllib.request import urlretrieve
from zipfile import ZipFile

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import PercentFormatter
import numpy as np
import pandas as pd
import pyreadstat
import statsmodels.formula.api as smf
from scipy.stats import chi2

ROOT = Path(__file__).resolve().parent
DATA_URL = "https://www.cdc.gov/brfss/annual_data/2022/files/LLCP2022XPT.zip"
HEALTH = ["general", "mental", "physical"]
BAR_BLUE, BAR_YELLOW = "#2872bb", "#ffdc2f"
NAMES = {
    "general": "Self-rated general health",
    "mental": "Poor mental health days",
    "physical": "Poor physical health days",
    "health_pc": "Health score (PC1)",
    "children": "Children in household",
    "employment": "Employment",
    "age": "Age group",
    "sex": "Recorded sex",
    "income": "Household income",
    "education": "Education",
    "marital": "Marital status",
    "exercise": "Exercise in past month",
    "smoking": "Smoking",
    "bmi": "BMI",
    "asthma": "Current asthma",
}
CATEGORIES = {
    "employment": ["Wage employee", "Self-employed", "Out of work ≥1 year",
                   "Out of work <1 year", "Homemaker", "Student", "Retired",
                   "Unable to work"],
    "age": ["18–24", "25–29", "30–34", "35–39", "40–44", "45–49", "50–54",
            "55–59", "60–64", "65–69", "70–74", "75–79", "80+"],
    "sex": ["Male", "Female"],
    "income": ["<10k", "10–<15k", "15–<20k", "20–<25k", "25–<35k", "35–<50k",
               "50–<75k", "75–<100k", "100–<150k", "150–<200k", "200k+"],
    "education": ["No schooling or kindergarten", "Grades 1–8", "Grades 9–11",
                  "High school diploma or GED", "Some college or technical school",
                  "College graduate"],
    "marital": ["Married", "Divorced", "Widowed", "Separated", "Never married",
                "Unmarried couple"],
    "exercise": ["Yes", "No"],
    "smoking": ["Current daily", "Current some days", "Former", "Never"],
}


def load_source(archive):
    """Read only the original variables used in the analysis."""
    if not archive.exists():
        archive.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(dir=archive.parent) as staging:
            downloaded = Path(staging) / "download.zip"
            urlretrieve(DATA_URL, downloaded)
            downloaded.replace(archive)
    columns = ["SLEPTIM1", "GENHLTH", "MENTHLTH", "PHYSHLTH", "CHILDREN",
               "EMPLOY1", "_AGEG5YR", "SEXVAR", "INCOME3", "EDUCA", "MARITAL",
               "EXERANY2", "_SMOKER3", "_BMI5", "_CASTHM1"]
    with ZipFile(archive) as source, tempfile.TemporaryDirectory() as staging:
        member, = [name for name in source.namelist() if name.strip().upper().endswith(".XPT")]
        transport = Path(staging) / "brfss.xpt"
        with source.open(member) as compressed, transport.open("wb") as output:
            shutil.copyfileobj(compressed, output)
        data, _ = pyreadstat.read_xport(transport, usecols=columns)
    return data[columns]


def prepare(raw):
    frame = pd.DataFrame(index=raw.index)
    frame["sleep_hours"] = raw.SLEPTIM1.where(raw.SLEPTIM1.between(1, 24))
    frame["general"] = raw.GENHLTH.where(raw.GENHLTH.between(1, 5))
    for key, column in [("mental", "MENTHLTH"), ("physical", "PHYSHLTH")]:
        days = raw[column].replace(88, 0)
        frame[key] = days.where(days.between(0, 30))
    children = raw.CHILDREN.replace(88, 0)
    frame["children"] = children.where(children.between(0, 87)).map(
        lambda count: "3+" if count >= 3 else str(int(count)) if pd.notna(count) else None
    )
    fields = dict(zip(CATEGORIES, ["EMPLOY1", "_AGEG5YR", "SEXVAR", "INCOME3",
                                    "EDUCA", "MARITAL", "EXERANY2", "_SMOKER3"]))
    for key, column in fields.items():
        frame[key] = raw[column].map(dict(enumerate(CATEGORIES[key], 1)))
    frame["bmi"] = raw["_BMI5"].where(raw["_BMI5"].between(1200, 9999)) / 100
    # CDC's derived indicator codes 1 as no current asthma and 2 as current asthma.
    frame["asthma"] = raw["_CASTHM1"].map({1: 0, 2: 1})
    missing = frame.isna().sum().rename("missing_rows").rename_axis("variable")
    # Track each exclusion once, in the order used to display the screening.
    flow = [{"field": "raw", "excluded": 0, "remaining": len(frame)}]
    eligible = pd.Series(True, index=frame.index)
    for field in frame:
        count_before = int(eligible.sum())
        eligible &= frame[field].notna()
        remaining = int(eligible.sum())
        flow.append({"field": field, "excluded": count_before - remaining, "remaining": remaining})
    data = frame.loc[eligible].copy()
    data["short_sleep"] = (data.sleep_hours < 7).astype(int)
    return data, missing, pd.DataFrame(flow)


def health_pca(data):
    measures = data[HEALTH]
    standardized = (measures - measures.mean()) / measures.std(ddof=1)
    correlation = standardized.corr().to_numpy()
    eigenvalues, axes = np.linalg.eigh(correlation)
    eigenvalues, axes = eigenvalues[::-1], axes[:, ::-1]
    if axes[:, 0].sum() < 0:
        axes[:, 0] *= -1
    shares = eigenvalues / eigenvalues.sum()
    loadings = axes * np.sqrt(eigenvalues)
    inverse = np.linalg.inv(correlation)
    partial = -inverse / np.sqrt(np.outer(inverse.diagonal(), inverse.diagonal()))
    np.fill_diagonal(partial, 0)
    off_diagonal = correlation - np.eye(len(HEALTH))
    cross = (off_diagonal ** 2).sum()
    kmo = cross / (cross + (partial ** 2).sum())
    dimensions = len(HEALTH)
    statistic = -(len(data) - 1 - (2 * dimensions + 5) / 6) * np.linalg.slogdet(correlation)[1]
    degrees = dimensions * (dimensions - 1) // 2
    p_value = chi2.sf(statistic, degrees)
    # Exploratory project rule, stated in the README and presentation.
    use_index = bool(kmo >= 0.5 and p_value < 0.05 and shares[0] >= 0.5
                     and (loadings[:, 0] >= 0.5).all())
    data["health_pc"] = standardized @ axes[:, 0]
    report = {
        "kmo": float(kmo), "bartlett_chi2": float(statistic), "bartlett_df": degrees,
        "bartlett_p": "<0.001" if p_value < 0.001 else f"{p_value:.3f}", "explained_variance": shares.tolist(),
        "pc1_weights": dict(zip(HEALTH, axes[:, 0].tolist())),
        "pc1_loadings": dict(zip(HEALTH, loadings[:, 0].tolist())),
        "use_index": use_index,
    }
    return report, pd.DataFrame(correlation, columns=HEALTH, index=HEALTH)


def fit_model(data, use_index, include_asthma=False):
    health_terms = ["health_pc"] if use_index else ["C(general)", "mental", "physical"]
    terms = health_terms + ["C(children)"] + [f"C({name})" for name in CATEGORIES] + ["bmi"]
    if include_asthma:
        terms.append("asthma")
    model = smf.logit("short_sleep ~ " + " + ".join(terms), data).fit(disp=False)
    if not model.mle_retvals["converged"] or not np.isfinite(model.params).all():
        raise RuntimeError("Logistic regression did not converge.")
    reference = {key: data[key].mode().iloc[0] for key in ["children", "general", *CATEGORIES]}
    reference.update({key: float(data[key].median()) for key in ["health_pc", "bmi", "mental", "physical"]})
    comparisons = {
        "children": ("0", "2"), "employment": ("Wage employee", "Unable to work"),
        "age": ("65–69", "35–39"), "sex": ("Female", "Male"),
        "income": ("75–<100k", "15–<20k"),
        "education": ("College graduate", "High school diploma or GED"),
        "marital": ("Married", "Never married"), "exercise": ("Yes", "No"),
        "smoking": ("Never", "Current daily"),
        "bmi": tuple(float(data.bmi.quantile(q)) for q in (0.25, 0.75)),
    }
    if include_asthma:
        reference["asthma"] = 0
        comparisons["asthma"] = (0, 1)
    if use_index:
        comparisons["health_pc"] = tuple(float(data.health_pc.quantile(q)) for q in (0.25, 0.75))
    else:
        comparisons.update({"general": (1, 4), "mental": (0, 10), "physical": (0, 10)})
    rows = []
    for key, (baseline, comparison) in comparisons.items():
        estimates = model.predict(pd.DataFrame([
            reference | {key: baseline}, reference | {key: comparison}
        ])).to_numpy()
        rows.append({
            "factor": NAMES[key], "variable": key,
            "baseline": baseline, "comparison": comparison,
            "baseline_probability": estimates[0], "comparison_probability": estimates[1],
            "difference_pp": 100 * (estimates[1] - estimates[0]),
        })
    contrasts = pd.DataFrame(rows).sort_values("difference_pp", key=abs, ascending=False)
    coefficients = pd.DataFrame({"coefficient": model.params, "odds_ratio": np.exp(model.params)})
    return contrasts, coefficients, reference, model


def grouped_rates(data):
    groups = {key: categories for key, categories in CATEGORIES.items()}
    groups["children"] = ["0", "1", "2", "3+"]
    groups["asthma"] = ["No current asthma", "Current asthma"]
    general_health = ["Excellent", "Very good", "Good", "Fair", "Poor"]
    groups["general"] = general_health
    group_data = data[list(groups)].copy()
    group_data["asthma"] = data.asthma.map(dict(enumerate(groups["asthma"])))
    group_data["general"] = data.general.map(dict(enumerate(general_health, 1)))

    day_groups = ["0 days", "1–7 days", "8–14 days", "15–30 days"]
    for key in ("mental", "physical"):
        groups[key] = day_groups
        group_data[key] = pd.cut(data[key], [-1, 0, 7, 14, 30], labels=day_groups)

    for key in ("bmi", "health_pc"):
        bands = pd.qcut(data[key], 4, duplicates="drop", precision=6)
        intervals = bands.cat.categories
        cutoffs = [item.right for item in intervals[:-1]]
        formatted = [f"{cutoff:.6g}" for cutoff in cutoffs]
        if not formatted:
            groups[key] = ["All values"]
        else:
            groups[key] = [f"≤ {formatted[0]}", *[
                f"> {low} to ≤ {high}" for low, high in zip(formatted, formatted[1:])
            ], f"> {formatted[-1]}"]
        group_data[key] = bands.cat.rename_categories(groups[key])

    results = []
    for key in NAMES:
        category = pd.Categorical(group_data[key], categories=groups[key], ordered=True)
        grouped = data.short_sleep.groupby(category, observed=False)
        counts = grouped.agg(n="size", short_sleep_n="sum", short_sleep_rate="mean")
        results.append(counts.reset_index(names="group").assign(variable=key))
    return pd.concat(results, ignore_index=True)


def plot_group_rates(rates, destination):
    folder = destination / "group_charts"
    folder.mkdir(exist_ok=True)
    axis_max = max(0.6, np.ceil(rates.short_sleep_rate.max() * 10) / 10 + 0.05)
    for key, rows in rates.groupby("variable", sort=False):
        fig, axes = plt.subplots(figsize=(7.6, 3.0) if key == "asthma" else (7.6, 5.2))
        if key == "asthma":
            points = rows.short_sleep_rate.to_numpy()
            axes.plot(points, [0, 0], color="#bbc6c8", linewidth=3, zorder=1)
            axes.scatter(points, [0, 0], color=["#20756e", "#a24b24"], s=100, zorder=3)
            for index, (label, rate) in enumerate(zip(rows.group, points)):
                offset = 13 if index == 0 else -15
                axes.annotate(f"{label}\n{rate:.1%}", (rate, 0), xytext=(0, offset),
                              textcoords="offset points", ha="center",
                              va="bottom" if index == 0 else "top", fontsize=11)
            axes.set(xlim=(0, 0.6), ylim=(-1, 1),
                     xlabel="Short sleep within group (unadjusted)", yticks=[],
                     title="Short sleep by current asthma status")
            axes.xaxis.set_major_formatter(PercentFormatter(1.0, decimals=0))
            axes.grid(axis="x", color="#e3e8e5")
            axes.spines[["top", "right", "left"]].set_visible(False)
        elif key in HEALTH:
            rates_in_order = rows.short_sleep_rate
            axes.plot(rows.group, rates_in_order, color="#20756e", marker="o",
                      linewidth=2.5, markersize=7, zorder=3)
            for index, rate in enumerate(rates_in_order):
                if pd.notna(rate):
                    axes.annotate(f"{rate:.1%}", (index, rate), xytext=(0, 10),
                                  textcoords="offset points", ha="center", fontsize=10)
            axes.set(title=NAMES[key], ylabel="Short sleep within group",
                     ylim=(0, axis_max * 1.10))
            axes.yaxis.set_major_formatter(PercentFormatter(1.0))
            axes.grid(axis="y", color="#dfe5e1", linewidth=0.75)
            axes.spines[["top", "right"]].set_visible(False)
        else:
            heights = rows.short_sleep_rate.fillna(0)
            colors = [(BAR_BLUE, BAR_YELLOW)[index % 2] for index in range(len(rows))]
            bars = axes.barh(rows.group, heights, color=colors)
            labels = [f"{rate:.1%}" if pd.notna(rate) else "No records" for rate in rows.short_sleep_rate]
            axes.bar_label(bars, labels=labels, padding=4, fontsize=9)
            axes.invert_yaxis()
            axes.set(xlim=(0, axis_max * 1.10), xlabel="Short sleep within group")
            axes.xaxis.set_major_formatter(PercentFormatter(1.0))
            axes.spines[["top", "right", "left"]].set_visible(False)
            axes.tick_params(axis="y", length=0)
        fig.tight_layout()
        fig.savefig(folder / f"{key}.png", dpi=180)
        plt.close(fig)


def plot_original_health_rates(rates, destination):
    ink, teal = "#172c35", "#176e67"
    figure, panels = plt.subplots(1, 3, figsize=(13, 4.25), sharey=True)
    figure.patch.set_facecolor("#f6f6f0")
    figure.subplots_adjust(left=0.09, right=0.97, top=0.72, bottom=0.17, wspace=0.17)
    figure.text(0.06, 0.88, "Short sleep by self-rated health measure",
                size=24, weight="bold", color=ink)
    panel_labels = {
        "general": ["Excellent", "Very good", "Good", "Fair", "Poor"],
        "mental": ["0", "1–7", "8–14", "15–30"],
        "physical": ["0", "1–7", "8–14", "15–30"],
    }
    for key, axes in zip(HEALTH, panels):
        rows = rates.loc[rates.variable.eq(key)]
        positions = range(len(rows))
        axes.set_facecolor(figure.get_facecolor())
        axes.plot(positions, rows.short_sleep_rate, color=teal, marker="o", lw=2.4, zorder=3)
        for index, rate in enumerate(rows.short_sleep_rate):
            if pd.notna(rate):
                axes.annotate(f"{rate:.1%}", (index, rate), xytext=(0, 8),
                              textcoords="offset points", ha="center",
                              fontsize=9, weight="bold", color=ink)
        axes.set_title(NAMES[key], loc="left", fontsize=13, weight="bold", color=ink)
        axes.set_xticks(positions, panel_labels[key], fontsize=9)
        axes.margins(x=0.12)
        axes.set_ylim(0, 0.62)
        axes.set_yticks([0, 0.2, 0.4, 0.6])
        axes.yaxis.set_major_formatter(PercentFormatter(1, decimals=0))
        axes.grid(axis="y", color="#dce4df")
        axes.spines[["top", "right", "left"]].set_visible(False)
        axes.tick_params(length=0, pad=6, labelcolor=ink)
        if key != "general":
            axes.set_xlabel("Days in the past 30 days", fontsize=10, color=ink)
    panels[0].set_ylabel("Short sleep within group", fontsize=10, color=ink)
    figure.savefig(destination / "original_health_short_sleep.png", dpi=160)
    plt.close(figure)


def plot_pca_summary(correlation, pca, destination):
    paper, ink, accent = "#f6f6f0", "#172c35", "#a24b24"
    figure = plt.figure(figsize=(12, 6.6), facecolor=paper)
    figure.text(0.07, 0.89, "Three health measures, one PCA score",
                size=25, weight="bold", color=ink)
    figure.text(0.17, 0.76, "Pairwise correlations", size=17, weight="bold", color=ink)
    figure.text(0.59, 0.76, "PC1 loadings", size=17, weight="bold", color=ink)

    matrix = figure.add_axes((0.17, 0.32, 0.23, 0.42), frameon=False)
    matrix.imshow(np.where(np.eye(3, dtype=bool)[..., None],
                           [0.09, 0.43, 0.40], [0.90, 0.91, 0.92]))
    labels = ["General health", "Poor mental\nhealth days", "Poor physical\nhealth days"]
    matrix.set_xticks(range(3), labels, fontsize=9)
    matrix.set_yticks(range(3), labels, fontsize=9)
    matrix.tick_params(length=0, pad=8, labelcolor=ink)
    for edge in (0.5, 1.5):
        matrix.axvline(edge, color=paper, lw=1.5)
        matrix.axhline(edge, color=paper, lw=1.5)
    for row, first in enumerate(HEALTH):
        for column, second in enumerate(HEALTH):
            matrix.text(column, row, f"{correlation.at[first, second]:.2f}",
                        ha="center", va="center", size=15, weight="bold",
                        color="white" if row == column else ink)

    for y, key in zip((0.65, 0.52, 0.39), HEALTH):
        figure.text(0.59, y, NAMES[key], size=13, color=ink)
        figure.text(0.93, y, f"{pca['pc1_loadings'][key]:.2f}",
                    size=15, weight="bold", color=accent, ha="right")
    figure.add_artist(plt.Line2D((0.07, 0.93), (0.22, 0.22), color="#cbd1d4", lw=1.2))
    figure.text(0.07, 0.09, f"{pca['explained_variance'][0]:.1%}",
                size=37, weight="bold", color=accent)
    figure.text(0.29, 0.135, "Variance explained by PC1", size=17, weight="bold", color=ink)
    figure.text(0.29, 0.085, "First component variance ÷ total variance of the three standardized inputs",
                size=11, color=ink)
    figure.savefig(destination / "pca_health_preview.png", dpi=150, facecolor=paper)
    plt.close(figure)


def make_charts(sleep_counts, contrasts, destination):
    hours = sleep_counts.set_index("hours").n
    figure, axes = plt.subplots(figsize=(9, 4))
    axes.bar(hours.index, hours, color=[BAR_YELLOW if hour < 7 else BAR_BLUE for hour in hours.index])
    axes.set(xlabel="Self-reported sleep (hours per 24 hours)", ylabel="Respondents",
             xticks=[1, 3, 5, 7, 9, 11, 13, 15, 17, 19, 21, 23])
    axes.spines[["top", "right"]].set_visible(False)
    figure.tight_layout()
    figure.savefig(destination / "sleep_distribution.png", dpi=180)
    plt.close(figure)

    figure, axes = plt.subplots(figsize=(9, 4.8))
    ordered = contrasts.iloc[::-1]
    axes.barh(ordered.factor, ordered.difference_pp,
              color=[BAR_YELLOW if item < 0 else BAR_BLUE for item in ordered.difference_pp])
    axes.axvline(0, color="#283d42", linewidth=0.8)
    axes.set_xlabel("Estimated short-sleep probability difference (percentage points)")
    axes.spines[["top", "right", "left"]].set_visible(False)
    figure.tight_layout()
    figure.savefig(destination / "adjusted_contrasts.png", dpi=180)
    plt.close(figure)


def run(archive, destination):
    destination.mkdir(parents=True, exist_ok=True)
    raw = load_source(archive)
    data, missing, flow = prepare(raw)
    pca, correlation = health_pca(data)
    contrasts, coefficients, reference, model = fit_model(data, pca["use_index"])
    expanded, _, _, asthma_model = fit_model(data, pca["use_index"], include_asthma=True)
    split_contrasts, _, split_reference, split_model = fit_model(data, use_index=False)
    split_contrasts = split_contrasts.set_index("variable").loc[HEALTH].reset_index()
    split_contrasts.to_csv(destination / "separate_health_contrasts.csv", index=False, float_format="%.6f")
    asthma_comparison = expanded.loc[expanded.variable.eq("asthma")].iloc[0]
    comparison_table = contrasts[["factor", "variable", "baseline", "comparison", "difference_pp"]].merge(
        expanded[["variable", "difference_pp"]], on="variable", suffixes=("_primary", "_with_asthma"),
        validate="one_to_one",
    )
    asthma_rates = data.groupby("asthma").short_sleep.agg(n="size", rate="mean")
    rates = grouped_rates(data)
    sleep_counts = (data.sleep_hours.astype(int).value_counts()
                    .reindex(range(1, 25), fill_value=0).rename_axis("hours")
                    .reset_index(name="n"))
    sleep_counts["sample_share"] = sleep_counts.n / len(data)
    sleep_counts.to_csv(destination / "sleep_hour_counts.csv", index=False, float_format="%.8f")
    flow.to_csv(destination / "sample_flow.csv", index=False)
    comparison_table.to_csv(destination / "asthma_sensitivity.csv", index=False, float_format="%.6f")
    missing.to_csv(destination / "missing_values.csv")
    correlation.to_csv(destination / "health_correlations.csv")
    rates.to_csv(destination / "sample_group_rates.csv", index=False, float_format="%.6f")
    contrasts.to_csv(destination / "adjusted_contrasts.csv", index=False, float_format="%.6f")
    coefficients.to_csv(destination / "model_coefficients.csv", float_format="%.6f")
    summary = {
        "raw_rows": len(raw), "valid_sleep_rows": int(flow.loc[flow.field.eq("sleep_hours"), "remaining"].item()), "analysis_rows": len(data),
        "short_sleep_n": int(data.short_sleep.sum()), "short_sleep_rate": float(data.short_sleep.mean()),
        "pca": pca, "reference_profile": reference,
        "log_likelihood": float(model.llf), "formula": model.model.formula,
        "separate_health_analysis": {
            "formula": split_model.model.formula,
            "reference_profile": split_reference,
        },
        "asthma_sensitivity": {
            "rows_excluded_at_asthma_step": int(flow.loc[flow.field.eq("asthma"), "excluded"].item()),
            "group_sizes": {"no_current": int(asthma_rates.at[0, "n"]),
                            "current": int(asthma_rates.at[1, "n"])},
            "sample_rates": {"no_current": float(asthma_rates.at[0, "rate"]),
                             "current": float(asthma_rates.at[1, "rate"])},
            "adjusted_difference_pp": float(asthma_comparison.difference_pp),
            "formula": asthma_model.model.formula,
        },
    }
    (destination / "summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2) + "\n")
    make_charts(sleep_counts, contrasts, destination)
    plot_group_rates(rates, destination)
    plot_original_health_rates(rates, destination)
    plot_pca_summary(correlation, pca, destination)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--archive", type=Path, default=ROOT / "data" / "2022.zip")
    parser.add_argument("--output", type=Path, default=ROOT / "results")
    options = parser.parse_args()
    run(options.archive, options.output)
