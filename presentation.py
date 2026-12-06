"""Build an editable English PowerPoint from the analysis outputs."""

import json
from pathlib import Path

import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

from analysis import NAMES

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
    text(slide, "Unadjusted rates by household children", 9.15, 3.0, 3.6, 0.8, 19, INK, True)
    groups = rates[rates.variable == "children"]
    text(slide, "\n".join(f"{row.group}     {row.short_sleep_rate:.1%}" for row in groups.itertuples()),
         9.15, 3.91, 3.6, 2.37, 20)

    slide = slide_for(deck, "Descriptive results", "Three views of self-rated health")
    picture(slide, "original_health_short_sleep.png", 0.65, 1.97, 12.0)
    text(slide, "Percentages are based on the number of respondents in each group.",
         0.73, 6.14, 11.8, 0.55, 18, MUTED)

    correlation = pd.read_csv(RESULTS / "health_correlations.csv", index_col=0)
    slide = slide_for(deck, "Principal component analysis", "How the three health measures relate")
    pairs = [
        ("General health and poor mental health days", "general", "mental"),
        ("General health and poor physical health days", "general", "physical"),
        ("Poor mental and poor physical health days", "mental", "physical"),
    ]
    rows = [("Pair of measures", "Pearson r")] + [
        (caption, f"{correlation.at[first, second]:.2f}") for caption, first, second in pairs
    ]
    appendix_table(slide, rows, 0.75, 2.03, [7.75, 2.0], row_height=0.45, font_size=19)
    text(slide, "Standardize each measure: z = (x − sample mean) / sample SD", 0.75, 4.18, 11.8, 0.55, 21, TEAL)
    text(slide, "Pearson correlation: rₓᵧ = Σᵢ (zₓᵢ × zᵧᵢ) / (n − 1)", 0.75, 4.91, 11.8, 0.55, 21, TEAL)
    text(slide, "For each person, multiply their two standardized values, then sum across people and divide by n − 1. Higher input values indicate poorer health.", 0.75, 5.71, 11.8, 0.92, 18, MUTED)

    slide = slide_for(deck, "Principal component analysis", "How one person’s health score is calculated")
    weights = pca["pc1_weights"]
    loadings = pca["pc1_loadings"]
    text(slide, "PCA finds the combination of the three standardized inputs with the largest variance. The first eigenvector of the correlation matrix gives its weights.", 0.75, 1.98, 11.8, 1.03, 21)
    equation = (f"PC1 = {weights['general']:.3f} × general z + {weights['mental']:.3f} × mental z"
                f" + {weights['physical']:.3f} × physical z")
    text(slide, equation, 0.75, 3.12, 11.8, 0.63, 23, TEAL, True)
    text(slide, f"Example: general z = 0, mental z = 1, physical z = 0. The score is {weights['mental']:.3f}.", 0.75, 3.99, 11.8, 0.82, 20)
    text(slide, f"The loadings are correlations of each input with the resulting score: general {loadings['general']:.2f}, mental {loadings['mental']:.2f}, physical {loadings['physical']:.2f}.", 0.75, 4.92, 11.8, 0.96, 20)
    text(slide, "All three weights are positive, so a worse value on any one measure raises the score when the other two are fixed.", 0.75, 6.05, 11.8, 0.78, 17, MUTED)

    slide = slide_for(deck, "Principal component analysis", "What the 57.8% measures")
    variances = [3 * share for share in pca["explained_variance"]]
    text(slide, "Each standardized input has variance 1. The total variance across the three inputs is 3.", 0.75, 2.03, 11.8, 0.77, 22)
    text(slide, f"The PCA variances (eigenvalues) are {variances[0]:.3f}, {variances[1]:.3f}, and {variances[2]:.3f}.", 0.75, 2.99, 11.8, 0.67, 21)
    text(slide, f"PC1 share = {variances[0]:.3f} ÷ 3 = {pca['explained_variance'][0]:.1%}", 0.75, 3.89, 11.8, 0.8, 27, TEAL, True)
    text(slide, "One score captures this share of the variation across people in the three health measures. The other two components account for the rest.", 0.75, 4.81, 11.8, 1.02, 20)
    text(slide, f"KMO = {pca['kmo']:.3f}. Bartlett χ²({pca['bartlett_df']}) = {pca['bartlett_chi2']:,.1f}, p {pca['bartlett_p']}. "
         "Bartlett tests whether all three pairwise correlations are zero.", 0.75, 6.05, 11.8, 0.79, 17, MUTED)

    slide = slide_for(deck, "Principal component analysis", "PCA results")
    picture(slide, "pca_health_preview.png", 1.33, 1.77, 9.4)

    slide = slide_for(deck, "Multivariable logistic regression", "Comparing associations on one probability scale")
    factor_count = len(contrasts)
    text(slide, f"The model includes {factor_count} factors together and estimates short-sleep probabilities.", 0.73, 2.04, 11.2, 1.15, 25)
    text(slide, "For each comparison, vary one factor and hold the others at a fixed profile. Use the sample mode for categorical factors and the median for continuous factors.", 0.73, 3.42, 11.35, 1.35, 23)
    text(slide, "Example  /  Compare two children with zero children", 0.73, 5.21, 11.35, 0.65, 22, TEAL, True)

    slide = slide_for(deck, "Adjusted associations", f"{best.factor} has the largest estimated gap")
    picture(slide, "adjusted_contrasts.png", 0.62, 1.80, 8.9)
    text(slide, f"{best.difference_pp:+.1f} pp", 9.68, 2.19, 3, 0.77, 35, TEAL, True)
    effect_label = "PC1 at the 75th versus 25th percentile" if best.variable == "health_pc" else f"{label(best.comparison)} versus {label(best.baseline)}"
    text(slide, effect_label, 9.68, 3.05, 3, 1.21, 19)
    text(slide, "The ranking depends on the chosen contrasts and reference profile.", 9.68, 4.52, 3, 1.54, 18, MUTED)

    slide = slide_for(deck, "Comparison details", "What each probability gap compares")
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

    slide = slide_for(deck, "Supplementary analysis", "Does current asthma change the main result?")
    text(slide, "Research hypothesis: current asthma is associated with more short sleep.", 0.72, 1.92, 11.85, 0.64, 22)
    text(slide, f"Both models use the same {summary['analysis_rows']:,} records. The second model adds current asthma as a separate factor.", 0.72, 2.73, 11.85, 0.89, 21)
    text(slide, f"{asthma['sample_rates']['current']:.1%} vs. {asthma['sample_rates']['no_current']:.1%}\nUnadjusted short-sleep rates with vs. without current asthma", 0.72, 3.94, 5.75, 1.48, 22, TEAL, True)
    text(slide, f"{asthma['adjusted_difference_pp']:+.1f} percentage points\nEstimated asthma gap after considering the other factors", 6.92, 3.94, 5.6, 1.48, 22, TEAL, True)
    text(slide, f"{best.factor} had the largest main-model gap: {comparison.difference_pp_primary:+.2f} pp before and {comparison.difference_pp_with_asthma:+.2f} pp after adding asthma.", 0.72, 5.77, 11.85, 0.95, 19, MUTED)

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
    text(slide, f"{best.factor} has the largest estimated absolute gap ({abs(best.difference_pp):.1f} percentage points) among the comparisons shown.", 0.72, 3.12, 11.96, 1.1, 23)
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
    group_appendix(deck, rates)
    deck.save(ROOT / "short_sleep_presentation.pptx")


if __name__ == "__main__":
    build()
