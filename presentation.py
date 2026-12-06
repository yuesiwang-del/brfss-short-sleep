"""Build an editable English PowerPoint from the analysis outputs."""

import json
from pathlib import Path

import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

from analysis import CATEGORIES, NAMES

ROOT = Path(__file__).resolve().parent
RESULTS = ROOT / "results"
INK = RGBColor.from_string("172C35")
TEAL = RGBColor.from_string("176E67")
MUTED = RGBColor.from_string("4B6069")
PAPER = RGBColor.from_string("F6F6F0")
WHITE = RGBColor.from_string("FFFFFF")


def text(slide, value, x, y, width, height, size=20, color=INK, bold=False):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(width), Inches(height))
    frame = box.text_frame
    frame.word_wrap = True
    for index, line in enumerate(value.splitlines()):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.text = line
        paragraph.space_after = Pt(8)
        paragraph.font.name = "Aptos"
        paragraph.font.size = Pt(size)
        paragraph.font.bold = bold
        paragraph.font.color.rgb = color
    return box


def code_panel(slide, code, x, y, width, height):
    box = text(slide, code, x, y, width, height, 17)
    box.fill.solid()
    box.fill.fore_color.rgb = RGBColor.from_string("EAF0F7")
    for paragraph in box.text_frame.paragraphs:
        paragraph.font.name = "Consolas"
        paragraph.space_after = Pt(3)


def slide_for(deck, section, title):
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = PAPER
    text(slide, section.upper(), 0.65, 0.4, 12, 0.36, 13, TEAL, True)
    text(slide, title, 0.65, 0.9, 12, 1.0, 32, INK, True)
    text(slide, f"BRFSS 2022  /  {len(deck.slides):02d}", 0.65, 7.03, 8, 0.3, 10, MUTED)
    return slide


def picture(slide, name, x, y, width):
    slide.shapes.add_picture(str(RESULTS / name), Inches(x), Inches(y), width=Inches(width))


def label(value):
    if pd.isna(value):
        return ""
    try:
        number = float(value)
    except ValueError:
        return str(value)
    return f"{number:.2f}".rstrip("0").rstrip(".")


def appendix_table(slide, rows, x, y, widths, row_height=0.34, font_size=11):
    table = slide.shapes.add_table(
        len(rows), len(widths), Inches(x), Inches(y), Inches(sum(widths)),
        Inches(row_height * len(rows)),
    ).table
    for column, width in zip(table.columns, widths):
        column.width = Inches(width)
    for row_index, values in enumerate(rows):
        table.rows[row_index].height = Inches(row_height)
        for column_index, value in enumerate(values):
            cell = table.cell(row_index, column_index)
            cell.text = value
            cell.margin_top = cell.margin_bottom = Pt(2)
            cell.margin_left = cell.margin_right = Pt(4)
            cell.fill.solid()
            cell.fill.fore_color.rgb = TEAL if row_index == 0 else WHITE if row_index % 2 else PAPER
            for paragraph in cell.text_frame.paragraphs:
                paragraph.font.name = "Aptos"
                paragraph.font.size = Pt(font_size)
                paragraph.font.bold = row_index == 0
                paragraph.font.color.rgb = WHITE if row_index == 0 else INK


def coefficient_appendix(deck, coefficients):
    categories = {"children": ["0", "1", "2", "3+"], **CATEGORIES}
    modeled_categories = {}
    for term in coefficients.index:
        if term.startswith("C("):
            field, _, category = term[2:].partition(")[T.")
            modeled_categories.setdefault(field, set()).add(category[:-1])
    reference = {
        field: next(iter(set(categories[field]) - included))
        for field, included in modeled_categories.items()
    }
    rows = []
    for term, row in coefficients.iterrows():
        if term == "Intercept":
            factor, level, baseline = "Intercept", "Baseline log-odds", "—"
        elif term.startswith("C("):
            field, _, level = term[2:].partition(")[T.")
            factor, level, baseline = NAMES[field], level[:-1], reference[field]
        else:
            factor, level, baseline = NAMES[term], "Per 1-unit increase", "—"
        rows.append((factor, level, baseline, f"{row.coefficient:+.3f}", f"{row.odds_ratio:.3f}"))

    for start in range(0, len(rows), 13):
        end = min(start + 13, len(rows))
        slide = slide_for(deck, "Regression appendix", "Main model coefficient estimates")
        text(slide, f"Terms {start+1}–{end} of {len(rows)}. The reference column gives the baseline category.",
             0.72, 1.89, 11.85, 0.4, 16, MUTED)
        table_rows = [("Factor", "Term or comparison level", "Reference category", "Coefficient", "exp(β)")]
        table_rows += rows[start:end]
        appendix_table(slide, table_rows, 0.72, 2.43, [2.5, 3.36, 3.64, 1.22, 1.1], row_height=0.29)
        text(slide, "exp(β) is the odds ratio for a comparison term. For the intercept it is the baseline odds.",
             0.72, 6.58, 11.8, 0.35, 12, MUTED)


def group_appendix(deck, rates):
    slide = slide_for(deck, "Descriptive appendix", "Sleep duration by reported hour")
    picture(slide, "sleep_distribution.png", 0.64, 2.15, 6.28)
    counts = pd.read_csv(RESULTS / "sleep_hour_counts.csv")
    for x, block in [(7.05, counts.iloc[:12]), (9.95, counts.iloc[12:])]:
        rows = [("Hours", "Count", "Sample %")]
        rows += [(str(row.hours), f"{row.n:,}", f"{row.sample_share:.2%}") for row in block.itertuples()]
        appendix_table(slide, rows, x, 1.87, [0.65, 0.92, 1.13])
    text(slide, "Percentages here use the full analysis sample as the denominator.", 0.73, 6.57, 12, 0.34, 12, MUTED)

    for key, groups in rates.groupby("variable", sort=False):
        slide = slide_for(deck, "Descriptive appendix", f"Short sleep by {NAMES[key].lower()}")
        picture(slide, f"group_charts/{key}.png", 0.64, 1.94, 6.25)
        rows = [("Group", "Group n", "Short sleep n", "Short sleep %")]
        rows += [
            (row.group, f"{row.n:,}", f"{row.short_sleep_n:,}",
             f"{row.short_sleep_rate:.1%}" if pd.notna(row.short_sleep_rate) else "—")
            for row in groups.itertuples()
        ]
        appendix_table(slide, rows, 7.02, 1.91, [2.34, 0.85, 1.14, 1.32], row_height=0.31)
        note = "Unadjusted percentages use each group's total as the denominator."
        if key in {"bmi", "health_pc", "mental", "physical"}:
            note += " Grouping is for descriptive display."
        text(slide, note, 0.73, 6.57, 12, 0.34, 12, MUTED)


def build():
    summary = json.loads((RESULTS / "summary.json").read_text())
    pca = summary["pca"]
    rates = pd.read_csv(RESULTS / "sample_group_rates.csv")
    contrasts = pd.read_csv(RESULTS / "adjusted_contrasts.csv")
    coefficients = pd.read_csv(RESULTS / "model_coefficients.csv", index_col=0)
    ranking = pd.read_csv(RESULTS / "factor_fit_contribution.csv")
    expanded = pd.read_csv(RESULTS / "expanded_contrasts_preview.csv", dtype={"level": str})
    strongest, second = ranking.iloc[0], ranking.iloc[1]
    best = contrasts.iloc[0]
    asthma = summary["asthma_sensitivity"]
    sensitivity = pd.read_csv(RESULTS / "asthma_sensitivity.csv")
    comparison = sensitivity.loc[sensitivity.variable.eq(best.variable)].iloc[0]
    deck = Presentation()
    deck.slide_width = Inches(13.333)
    deck.slide_height = Inches(7.5)

    slide = slide_for(deck, "Applied statistics", "Factors associated with short sleep in adults")
    text(slide, "2022 Behavioral Risk Factor Surveillance System", 0.7, 2.03, 11.9, 0.75, 25, TEAL)
    text(slide, "How strongly are health, household characteristics, and other factors associated with short sleep in the analyzed sample?", 0.7, 3.07, 10.7, 1.36, 27)
    text(slide, "Principal component analysis and multivariable logistic regression", 0.7, 5.62, 11.9, 0.78, 20, MUTED)

    slide = slide_for(deck, "Data and outcome", "Short sleep is less than seven hours")
    for x, key, caption in [
        (0.72, "raw_rows", "Records in CDC file"),
        (4.65, "valid_sleep_rows", "Valid sleep responses"),
        (8.58, "analysis_rows", "Complete analysis records"),
    ]:
        text(slide, f"{summary[key]:,}", x, 2.12, 3.75, 0.74, 35, TEAL, True)
        text(slide, caption, x, 2.89, 3.75, 0.67, 18)
    text(slide, "Outcome\n<7 hours = 1\n7 hours or more = 0", 0.72, 4.08, 3.75, 2.15, 21)
    text(slide, "13 original explanatory variables\nThree health measures plus ten demographic and behavioral factors. Valid asthma status is required for the shared sample.", 4.67, 3.96, 7.8, 2.35, 21)

    slide = slide_for(deck, "Descriptive results", f"{summary['short_sleep_rate']:.1%} of the analyzed sample reported short sleep")
    picture(slide, "sleep_distribution.png", 0.65, 1.95, 8.2)
    text(slide, f"{summary['short_sleep_n']:,} respondents", 9.15, 2.13, 3.6, 0.56, 22, TEAL, True)
    text(slide, "Yellow: <7 hours  •  Blue: 7 hours or more", 0.69, 6.20, 7.84, 0.46, 13, MUTED)
    text(slide, "Unadjusted rates by household children", 9.15, 3.0, 3.6, 0.8, 19, INK, True)
    groups = rates[rates.variable == "children"]
    text(slide, "\n".join(f"{row.group}     {row.short_sleep_rate:.1%}" for row in groups.itertuples()),
         9.15, 3.91, 3.6, 2.37, 20)

    slide = slide_for(deck, "Descriptive results", "Three views of self-rated health")
    picture(slide, "original_health_short_sleep.png", 0.65, 1.97, 12.0)
    text(slide, "Percentages are based on the number of respondents in each group.",
         0.73, 6.14, 11.8, 0.55, 18, MUTED)

    correlation = pd.read_csv(RESULTS / "health_correlations.csv", index_col=0)
    slide = slide_for(deck, "Principal component analysis", "Do the three health measures move together?")
    pairs = [
        ("General health and poor mental health days", "general", "mental"),
        ("General health and poor physical health days", "general", "physical"),
        ("Poor mental and poor physical health days", "mental", "physical"),
    ]
    rows = [("Pair of measures", "Pearson r")] + [
        (caption, f"{correlation.at[first, second]:.2f}") for caption, first, second in pairs
    ]
    appendix_table(slide, rows, 0.75, 1.98, [4.55, 0.9], row_height=0.63, font_size=15)
    text(slide, "Standardize each input\n z = (x − sample mean) / sample SD",
         6.55, 1.97, 5.95, 0.92, 19, TEAL)
    text(slide, "Pearson rₓᵧ = Σᵢ (zₓᵢ × zᵧᵢ) / (n − 1)", 6.55, 3.06, 5.95, 0.59, 19, TEAL)
    code_panel(slide, "X = data[HEALTH]\nZ = (X - X.mean()) / X.std(ddof=1)\nR = Z.corr().to_numpy()",
               6.55, 3.83, 5.95, 1.3)
    text(slide, "All three pairs are positively correlated. For example, people reporting more poor mental health days also tend to rate their general health worse (r = 0.27).",
         0.75, 5.51, 11.78, 1.0, 19, MUTED)

    slide = slide_for(deck, "Principal component analysis", "How one person’s health score is calculated")
    weights = pca["pc1_weights"]
    loadings = pca["pc1_loadings"]
    text(slide, "PCA takes the eigenvector w for the largest eigenvalue λ₁ of the correlation matrix R.",
         0.75, 1.95, 11.8, 0.62, 20)
    text(slide, "R w = λ₁ w     •     Scoreᵢ = zᵢ · w", 0.75, 2.7, 11.8, 0.58, 21, TEAL)
    equation = (f"Score = {weights['general']:.3f} × general z + {weights['mental']:.3f} × mental z"
                f" + {weights['physical']:.3f} × physical z")
    text(slide, equation, 0.75, 3.31, 11.8, 0.63, 22, TEAL, True)
    code_panel(slide, "eig, vec = np.linalg.eigh(R)\nw = vec[:, -1]\nif w.sum() < 0:\n    w = -w\nscore = Z @ w",
               0.75, 4.04, 7.15, 2.45)
    text(slide, f"Example\nAt (0, 1, 0), only the mental-health term contributes.\nScore = {weights['mental']:.3f}.",
         8.17, 4.18, 4.42, 1.83, 19)
    text(slide, "Higher scores indicate poorer self-rated health.", 8.17, 6.22, 4.42, 0.54, 14, MUTED)

    slide = slide_for(deck, "Principal component analysis", "How closely each measure tracks the score")
    variances = [3 * share for share in pca["explained_variance"]]
    rows = [("Original health measure", "PC1 loading")] + [
        (NAMES[key], f"{loadings[key]:.2f}") for key in ("general", "mental", "physical")
    ]
    appendix_table(slide, rows, 0.75, 2.0, [4.35, 1.3], row_height=0.56, font_size=16)
    text(slide, "Each loading is the correlation between one standardized input and the resulting PC1 score.",
         6.72, 2.0, 5.85, 0.97, 19)
    text(slide, "Loadingⱼ = corr(zⱼ, score) = wⱼ × √λ₁", 6.72, 3.22, 5.85, 0.65, 19, TEAL)
    code_panel(slide, "loadings = w * np.sqrt(eig[-1])", 6.72, 4.08, 5.85, 0.6)
    text(slide, f"Example: physical health loading = {weights['physical']:.3f} × √{variances[0]:.3f} ≈ {loadings['physical']:.2f}.",
         0.75, 5.34, 11.8, 0.72, 21, MUTED)

    slide = slide_for(deck, "Principal component analysis", f"What the {pca['explained_variance'][0]:.1%} measures")
    text(slide, "The three standardized inputs each have variance 1. Their total variance is 3.",
         0.75, 1.99, 11.8, 0.71, 22)
    text(slide, f"PC1 variance = λ₁ = {variances[0]:.3f}", 0.75, 2.84, 11.8, 0.62, 22)
    text(slide, f"Variance explained = λ₁ / Σλ = {variances[0]:.3f} ÷ 3 ≈ {pca['explained_variance'][0]:.1%}",
         0.75, 3.62, 11.8, 0.71, 24, TEAL, True)
    code_panel(slide, "share = eig[-1] / eig.sum()", 0.75, 4.52, 7.2, 0.64)
    text(slide, "One score captures a little over half of the variation across people in the three health measures.",
         0.75, 5.35, 11.8, 0.84, 19)
    text(slide, f"KMO = {pca['kmo']:.3f}. Bartlett χ²({pca['bartlett_df']}) = {pca['bartlett_chi2']:,.1f}, p {pca['bartlett_p']}. "
         "Bartlett tests whether all three pairwise correlations are zero.", 0.75, 6.26, 11.8, 0.57, 15, MUTED)

    slide = slide_for(deck, "Principal component analysis", "PCA results")
    picture(slide, "pca_health_preview.png", 1.33, 1.77, 9.4)

    slide = slide_for(deck, "Multivariable logistic regression", "From observed sleep to a probability gap")
    text(slide, "Set up the data", 0.73, 1.98, 3.7, 0.55, 23, TEAL, True)
    text(slide, "Code the actual outcome as 1 for sleep under 7 hours and 0 otherwise.", 0.73, 2.59, 3.7, 1.10, 20)
    text(slide, "Fit one model", 4.78, 1.98, 3.7, 0.55, 23, TEAL, True)
    text(slide, "Use everyone’s observed 0s and 1s to estimate one shared set of coefficients.", 4.78, 2.59, 3.7, 1.18, 20)
    text(slide, "Compare two profiles", 8.77, 1.98, 3.8, 0.55, 23, TEAL, True)
    text(slide, "Change one factor, keep the others fixed, and subtract the two estimated probabilities.", 8.77, 2.59, 3.8, 1.18, 20)
    code_panel(slide, "data['short_sleep'] = (data.sleep_hours < 7).astype(int)", 0.73, 4.24, 11.84, 0.66)
    text(slide, f"{summary['analysis_rows']:,} records and {len(contrasts)} factors. The health score and BMI enter as numbers. Other factors use categories with a reference level.",
         0.73, 5.58, 11.8, 0.95, 19, MUTED)

    slide = slide_for(deck, "Multivariable logistic regression", "How the model calculates a probability")
    text(slide, "ηᵢ = β₀ + β₁xᵢ₁ + β₂xᵢ₂ + … + βₖxᵢₖ", 0.73, 2.03, 11.82, 0.57, 24, TEAL, True)
    text(slide, "Multiply each input by its coefficient and add the intercept. The inputs differ by person. The coefficients are shared across all people.",
         0.73, 2.71, 11.82, 0.91, 20)
    text(slide, "pᵢ = 1 / (1 + exp(−ηᵢ))", 0.73, 3.87, 11.82, 0.57, 24, TEAL, True)
    text(slide, "This converts the total to a probability between 0 and 1. For example, η = 0 gives p = 0.50.",
         0.73, 4.56, 11.82, 0.72, 20)
    code_panel(slide, "eta = X @ beta\np = 1 / (1 + np.exp(-eta))", 0.73, 5.62, 7.7, 1.0)

    slide = slide_for(deck, "Multivariable logistic regression", "How the observed outcomes determine the coefficients")
    text(slide, "Log-likelihood:  ℓ(β) = Σᵢ [yᵢ log(pᵢ) + (1 − yᵢ) log(1 − pᵢ)]",
         0.73, 2.04, 11.9, 0.64, 22, TEAL, True)
    text(slide, "If someone actually reported short sleep, the model gets credit for a high p. If they did not, it gets credit for a high 1 − p.",
         0.73, 2.85, 11.8, 1.0, 20)
    text(slide, "Maximum likelihood adjusts the coefficients until the sum above is as high as possible.",
         0.73, 4.04, 11.8, 0.69, 20)
    code_panel(slide, "formula = 'short_sleep ~ ' + ' + '.join(terms)\nmodel = smf.logit(formula, data).fit(disp=False)\nbeta = model.params",
               0.73, 5.06, 10.6, 1.37)

    if "health_pc" in coefficients.index:
        health_beta = coefficients.at["health_pc", "coefficient"]
        text(slide, f"Fitted example: a one-unit higher health score adds {health_beta:.3f} to the log-odds, with other inputs fixed.",
             0.73, 6.54, 11.8, 0.39, 14, MUTED)

    slide = slide_for(deck, "Multivariable logistic regression", "Two estimates, one difference in percentage points")
    health = contrasts.loc[contrasts.variable.eq("health_pc")]
    if not health.empty:
        health_row = health.iloc[0]
        label_text = f"Health score at the 25th percentile: {health_row.baseline_probability:.2%}\nHealth score at the 75th percentile: {health_row.comparison_probability:.2%}"
        result = f"{health_row.comparison_probability:.2%} − {health_row.baseline_probability:.2%} = {health_row.difference_pp:+.2f} percentage points"
    else:
        label_text = f"{best.factor}: {best.baseline_probability:.2%} at baseline, {best.comparison_probability:.2%} at comparison"
        result = f"{best.comparison_probability:.2%} − {best.baseline_probability:.2%} = {best.difference_pp:+.2f} percentage points"
    text(slide, "Keep the other factors fixed at the sample mode for categories or median for numeric values.",
         0.73, 1.98, 11.82, 0.74, 20)
    text(slide, label_text, 0.73, 2.83, 11.82, 1.0, 21)
    text(slide, result, 0.73, 3.96, 11.82, 0.57, 24, TEAL, True)
    code_panel(slide, "profiles = pd.DataFrame([baseline, comparison])\np0, p1 = model.predict(profiles)\ngap_pp = 100 * (p1 - p0)",
               0.73, 4.83, 10.65, 1.41)

    slide = slide_for(deck, "Initial comparison", "One selected comparison per factor")
    picture(slide, "adjusted_contrasts.png", 0.61, 1.83, 8.8)
    text(slide, "The model uses all eight employment categories. This chart shows one pair for employment: unable to work vs. wage employee.",
         9.65, 2.04, 3.02, 2.39, 19)
    text(slide, "Would the largest gap change if we showed every category?",
         9.65, 4.64, 3.02, 1.38, 21, TEAL, True)

    slide = slide_for(deck, "Expanded comparison", "Showing all categories changes the largest gap")
    children = expanded.loc[expanded.variable.eq("children")].set_index("level")
    health_gap = contrasts.loc[contrasts.variable.eq("health_pc"), "difference_pp"].item()
    example_rows = [
        ("Comparison", "Adjusted short-sleep gap"),
        ("2 children vs. 0 children", f"{children.at['2', 'difference_pp']:+.2f} percentage points"),
        ("3 or more children vs. 0 children", f"{children.at['3+', 'difference_pp']:+.2f} percentage points"),
        ("Health score at P75 vs. P25", f"{health_gap:+.2f} percentage points"),
    ]
    appendix_table(slide, example_rows, 0.75, 2.05, [7.65, 3.7], row_height=0.56, font_size=17)
    text(slide, "For each categorical factor, compare every category with the same reference. The probabilities come from the same fitted model.",
         0.75, 4.61, 11.8, 0.97, 20)
    text(slide, "The biggest gap depends on which pair is shown. To rank whole factors, we need a measure that includes every model term for each factor.",
         0.75, 5.75, 11.8, 0.99, 20, TEAL, True)

    slide = slide_for(deck, "Whole-factor ranking", "Compare each factor as a whole")
    text(slide, "Fit the full model with all 11 factors. Then remove one complete factor at a time and refit the other ten on the same records.",
         0.72, 2.0, 11.8, 0.98, 22)
    text(slide, "For employment, remove all seven coefficients for its eight categories together. For the health score, remove its one coefficient.",
         0.72, 3.3, 11.8, 1.04, 22)
    text(slide, "Fit loss = full model log-likelihood − reduced model log-likelihood",
         0.72, 4.72, 11.8, 0.66, 22, TEAL, True)
    text(slide, "A larger drop means that factor added more information about short sleep after accounting for the others.",
         0.72, 5.74, 11.8, 0.84, 19, MUTED)

    slide = slide_for(deck, "Main result", f"{strongest.factor} contributes most to model fit")
    picture(slide, "factor_fit_contribution.png", 0.65, 1.8, 9.1)
    text(slide, f"{strongest.log_likelihood_loss:,.1f}", 9.93, 2.27, 2.9, 0.75, 32, TEAL, True)
    text(slide, "Fit loss without the top-ranked factor", 9.93, 3.04, 2.75, 0.93, 18)
    text(slide, f"{second.factor} ranked second ({second.log_likelihood_loss:,.1f}).",
         9.93, 4.36, 2.75, 1.25, 18, MUTED)

    slide = slide_for(deck, "Supplementary analysis", "How does the health contrast change with asthma?")
    text(slide, "Research hypothesis: current asthma is associated with more short sleep.", 0.72, 1.92, 11.85, 0.64, 22)
    text(slide, f"Both models use the same {summary['analysis_rows']:,} records. The second model adds current asthma as a separate factor.", 0.72, 2.73, 11.85, 0.89, 21)
    picture(slide, "group_charts/asthma.png", 0.72, 3.65, 5.65)
    text(slide, f"{asthma['adjusted_difference_pp']:+.1f} percentage points\nEstimated asthma gap after considering the other factors",
         7.0, 3.99, 5.55, 1.46, 22, TEAL, True)
    text(slide, f"For the selected {best.factor.lower()} comparison, the gap is {comparison.difference_pp_primary:+.2f} pp before and {comparison.difference_pp_with_asthma:+.2f} pp after adding asthma.", 0.72, 6.03, 11.85, 0.82, 19, MUTED)

    slide = slide_for(deck, "Supplementary analysis", "Mental and physical health considered separately")
    text(slide, f"On the same {summary['analysis_rows']:,} records, replace the PCA score with all three original health measures. Keep the ten other factors from the main model.",
         0.72, 1.94, 11.82, 0.93, 20)
    separate = pd.read_csv(RESULTS / "separate_health_contrasts.csv").set_index("variable")
    labels = {"general": "Fair vs. excellent general health",
              "mental": "10 vs. 0 poor mental health days",
              "physical": "10 vs. 0 poor physical health days"}
    rows = [("Comparison", "Baseline", "Comparison", "Gap (pp)")]
    rows += [(labels[key], f"{row.baseline_probability:.1%}", f"{row.comparison_probability:.1%}",
              f"{row.difference_pp:+.2f}") for key, row in separate.iterrows()]
    appendix_table(slide, rows, 0.73, 3.08, [5.62, 1.8, 2.1, 1.72], row_height=0.47, font_size=17)
    text(slide, "Change one measure at a time and hold the other two health measures and the remaining factors at the same values.",
         0.72, 5.34, 11.82, 0.91, 20, MUTED)

    slide = slide_for(deck, "Conclusions and limitations", "Poorer health is associated with more short sleep")
    text(slide, f"PC1 accounts for {pca['explained_variance'][0]:.1%} of variance in the three standardized health measures.", 0.72, 1.98, 11.96, 0.87, 23)
    text(slide, f"{strongest.factor} ranks first among the 11 factors by loss of model fit after removal. {second.factor} ranks second.", 0.72, 3.12, 11.96, 1.1, 23)
    text(slide, "The data are cross-sectional and self-reported. The model describes associations in the unweighted complete-case sample. Missing records and the survey design limit generalization.", 0.72, 4.77, 11.8, 1.38, 22, MUTED)

    slide = slide_for(deck, "References", "Data and course materials")
    links = [
        ("CDC 2022 BRFSS annual data and documentation",
         "https://www.cdc.gov/brfss/annual_data/annual_2022.html"),
        ("CDC short sleep indicator definition",
         "https://www.cdc.gov/cdi/indicator-definitions/sleep.html"),
    ]
    for i, (caption, link) in enumerate(links):
        box = text(slide, caption, 0.72, 2.03 + i * 0.81, 11.7, 0.53, 22, TEAL)
        box.text_frame.paragraphs[0].runs[0].hyperlink.address = link
    text(slide, "Applied Statistics course slides\nChap M12: principal component analysis\nChap 11 §11-10: logistic regression",
         0.72, 4.15, 11.7, 2.08, 21)
    slide = slide_for(deck, "Regression appendix", "What each probability gap compares")
    table = slide.shapes.add_table(len(contrasts) + 1, 4, Inches(0.73), Inches(1.86), Inches(11.85), Inches(4.45)).table
    for index, width in enumerate([3.24, 3.58, 3.63, 1.4]):
        table.columns[index].width = Inches(width)
    rows = [("Factor", "Baseline", "Comparison", "Gap (pp)")]
    rows += [(item.factor, label(item.baseline), label(item.comparison), f"{item.difference_pp:+.1f}")
             for item in contrasts.itertuples()]
    for row_index, row in enumerate(rows):
        table.rows[row_index].height = Inches(0.35)
        for col_index, value in enumerate(row):
            cell = table.cell(row_index, col_index)
            cell.text = value
            cell.fill.solid()
            cell.fill.fore_color.rgb = TEAL if row_index == 0 else WHITE if row_index % 2 else PAPER
            for paragraph in cell.text_frame.paragraphs:
                paragraph.font.name = "Aptos"
                paragraph.font.size = Pt(13)
                paragraph.font.bold = row_index == 0
                paragraph.font.color.rgb = WHITE if row_index == 0 else INK

    slide = slide_for(deck, "Regression appendix", "All category comparisons by factor")
    picture(slide, "expanded_contrasts_preview.png", 0.82, 1.83, 5.07)
    text(slide, "Each panel sets one reference to zero and shows how the other categories compare with it.",
         6.44, 2.34, 5.8, 1.23, 23)
    text(slide, "The health score and BMI use their 75th and 25th percentile values.",
         6.44, 3.96, 5.8, 1.02, 20)
    link = text(slide, "Open the full-size chart", 6.44, 5.48, 5.8, 0.55, 20, TEAL, True)
    link.text_frame.paragraphs[0].runs[0].hyperlink.address = (
        "https://github.com/yuesiwang-del/brfss-short-sleep/blob/main/results/expanded_contrasts_preview.png"
    )
    coefficient_appendix(deck, coefficients)
    group_appendix(deck, rates)
    deck.save(ROOT / "short_sleep_presentation.pptx")


if __name__ == "__main__":
    build()
