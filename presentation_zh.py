"""Build the Chinese course presentation from the published analysis outputs."""

import json
from pathlib import Path
from tempfile import TemporaryDirectory

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
from matplotlib.ticker import PercentFormatter
import numpy as np
import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from analysis import BAR_BLUE, BAR_YELLOW, CATEGORIES, HEALTH, ROOT

RESULTS = ROOT / "results"
HEADER = ROOT / "assets" / "must_header.png"
SOURCE_REVISION = "8c307d6cd8a72ad10c33e82b33cc61d8313137e5"
GITHUB = "https://github.com/yuesiwang-del/brfss-short-sleep"
BLUE, YELLOW = BAR_BLUE, BAR_YELLOW
INK, MUTED, PAPER = "#192840", "#4b6077", "#ffffff"
GREEN, ORANGE = "#176e67", "#a24b24"
FONT = "Noto Sans CJK SC"
TITLES = {
    "general": "自评总体健康", "mental": "心理健康不佳天数", "physical": "身体健康不佳天数",
    "health_pc": "综合自评健康分数", "children": "家中未成年儿童人数", "employment": "就业状况",
    "age": "年龄组", "sex": "记录性别", "income": "家庭年收入", "education": "教育程度",
    "marital": "婚姻状况", "exercise": "过去一个月是否运动", "smoking": "吸烟状况",
    "bmi": "BMI", "asthma": "当前哮喘",
}
TRANSLATIONS = {
    "employment": ["受薪就业", "自雇", "失业≥1年", "失业不足1年", "料理家务", "学生", "退休", "无法工作"],
    "sex": ["男", "女"],
    "education": ["未上学／幼儿园", "1–8 年级", "9–11 年级", "高中或同等学历", "部分大学／技校", "大学毕业"],
    "marital": ["已婚", "离婚", "丧偶", "分居", "从未结婚", "未婚同居"],
    "exercise": ["有运动", "没运动"],
    "smoking": ["目前每天吸烟", "目前有时吸烟", "曾经吸烟", "从不吸烟"],
}
LEVELS = {key: dict(zip(CATEGORIES[key], names, strict=True)) for key, names in TRANSLATIONS.items()}
LEVELS["general"] = dict(zip(["Excellent", "Very good", "Good", "Fair", "Poor"],
                            ["极好", "很好", "好", "一般", "差"], strict=True))
LEVELS["asthma"] = {"No current asthma": "无当前哮喘", "Current asthma": "有当前哮喘"}
PANEL_PAGES = [
    ("分组结果｜家庭、年龄、就业与性别", ["children", "age", "employment", "sex"]),
    ("分组结果｜收入、教育、婚姻与运动", ["income", "education", "marital", "exercise"]),
    ("分组结果｜三项自评健康与吸烟", ["general", "mental", "physical", "smoking"]),
    ("分组结果｜BMI、综合健康与哮喘", ["bmi", "health_pc", "asthma"]),
]


def color(value):
    return RGBColor.from_string(value.lstrip("#").upper())


def format_font(paragraph, size, shade=INK, bold=False, font=FONT):
    paragraph.font.name = font
    paragraph.font.size = Pt(size)
    paragraph.font.bold = bold
    paragraph.font.color.rgb = color(shade)
    properties = paragraph._p.get_or_add_pPr().get_or_add_defRPr()
    east_asian = properties.find(qn("a:ea"))
    if east_asian is None:
        east_asian = OxmlElement("a:ea")
        properties.append(east_asian)
    east_asian.set("typeface", FONT)


def textbox(slide, value, x, y, width, height, size=21, shade=INK, bold=False, font=FONT):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(width), Inches(height))
    frame = shape.text_frame
    frame.word_wrap = True
    frame.margin_left = frame.margin_right = Pt(2)
    frame.margin_top = frame.margin_bottom = Pt(1)
    for index, line in enumerate(value.splitlines()):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.text = line
        paragraph.space_after = Pt(4)
        format_font(paragraph, size, shade, bold, font)
    return shape


def filled(shape, shade):
    shape.fill.solid()
    shape.fill.fore_color.rgb = color(shade)
    shape.line.fill.background()


def slide_for(deck, section, title):
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color(PAPER)
    slide.shapes.add_picture(str(HEADER), 0, 0, width=deck.slide_width)
    filled(slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(0.554), deck.slide_width, Inches(0.035)), "#ffde31")
    textbox(slide, title, 0.65, 0.76, 12.0, 0.61, 28, INK, True)
    textbox(slide, f"BRFSS 2022  /  {len(deck.slides):02d}", 0.65, 7.13, 5, 0.21, 9, MUTED)
    textbox(slide, section, 10.0, 7.13, 2.75, 0.21, 9, MUTED)
    return slide


def rule(slide, x, y, width, shade="#D8E1EB", height=.024):
    filled(slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y),
                                  Inches(width), Inches(height)), shade)


def arrow(slide, x, y, width=.29):
    filled(slide.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(x), Inches(y),
                                  Inches(width), Inches(.27)), BLUE)


def vertical_list(slide, items, x, y, width, spacing):
    for index, (title, detail) in enumerate(items, 1):
        top = y + (index - 1) * spacing
        textbox(slide, f"{index:02d}", x, top, .53, .35, 15, BLUE, True)
        textbox(slide, title, x+.62, top, width-.63, .40, 18, INK, True)
        textbox(slide, detail, x+.62, top+.43, width-.63, spacing-.46, 15, MUTED)
        if index < len(items):
            rule(slide, x+.62, top+spacing-.05, width-.65)


def test_steps(slide, steps):
    for index, (label, detail) in enumerate(steps):
        column = 0 if index < 4 else 1
        row = index if column == 0 else index - 4
        x = .72 if column == 0 else 6.89
        y = 1.62 + row * 1.24
        textbox(slide, f"{index + 1:02d}", x, y, .46, .37, 16, BLUE, True)
        textbox(slide, label, x + .53, y, 5.04, .39, 18, INK, True)
        textbox(slide, detail, x + .53, y + .44, 5.04, .70, 15, MUTED)
        if row < (3 if column == 0 else 2):
            rule(slide, x + .53, y + 1.18, 5.04)


def takeaway(slide, value, y=6.19, height=.55):
    band = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(.72), Inches(y),
                                  Inches(11.9), Inches(height))
    band.adjustments[0] = .12
    filled(band, "#FFF0A5")
    textbox(slide, value, .91, y + .085, 11.49, height - .13, 17, INK, True)


def source_image(slide, filename, first, last, x, y, width, extra=()):
    path = ROOT / "assets" / "github" / f"{Path(filename).stem}_{first}_{last}.png"
    shape = picture(slide, path, x, y, width)
    end = extra[-1] if extra else last
    shape.click_action.hyperlink.address = f"{GITHUB}/blob/{SOURCE_REVISION}/{filename}#L{first}-L{end}"


def table(slide, rows, y, widths, row_height=0.4, size=15, x=0.72):
    grid = slide.shapes.add_table(len(rows), len(widths), Inches(x), Inches(y),
                                  Inches(sum(widths)), Inches(row_height * len(rows))).table
    for column, width in zip(grid.columns, widths):
        column.width = Inches(width)
    for index, row in enumerate(rows):
        grid.rows[index].height = Inches(row_height)
        for col, value in enumerate(row):
            cell = grid.cell(index, col)
            cell.text = str(value)
            cell.margin_top = cell.margin_bottom = Pt(2)
            cell.margin_left = cell.margin_right = Pt(5)
            cell.fill.solid()
            cell.fill.fore_color.rgb = color(BLUE if index == 0 else PAPER if index % 2 else "#edf3f9")
            for paragraph in cell.text_frame.paragraphs:
                format_font(paragraph, size, PAPER if index == 0 else INK, index == 0)


def picture(slide, path, x, y, width):
    return slide.shapes.add_picture(str(path), Inches(x), Inches(y), width=Inches(width))


def configure_plot_fonts():
    candidates = [
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
    ]
    for candidate in candidates:
        if Path(candidate).exists():
            font_manager.fontManager.addfont(candidate)
            plt.rcParams["font.family"] = font_manager.FontProperties(fname=candidate).get_name()
            return
    raise RuntimeError("Install Noto Sans CJK or WenQuanYi Zen Hei to build the Chinese charts.")


def cn_level(key, value):
    value = str(value)
    if key in {"mental", "physical"}:
        return value.replace(" days", " 天")
    if key == "income":
        return value.replace("k", "")
    if key == "children":
        return "3 个及以上" if value == "3+" else f"{value} 个"
    return LEVELS.get(key, {}).get(value, value)


def chart_group(key, rows, path):
    figure, axes = plt.subplots(figsize=(8.3, 3.75))
    values = rows.short_sleep_rate.to_numpy()
    labels = [cn_level(key, item) for item in rows.group]
    positions = range(len(rows))
    if key == "health_pc" or key == "bmi":
        labels = ["最低四分位组", "第二四分位组", "第三四分位组", "最高四分位组"]
    if key == "asthma":
        axes.plot(values, [0, 0], color="#aebbc8", lw=3, zorder=1)
        axes.scatter(values, [0, 0], color=[GREEN, ORANGE], s=60, zorder=3)
        for index, (label, value) in enumerate(zip(labels, values, strict=True)):
            axes.annotate(f"{label}  {value:.1%}", (value, 0),
                          xytext=(0, 13 if index == 0 else -20), textcoords="offset points",
                          ha="center", fontsize=11)
        axes.set(xlim=(0, 0.65), ylim=(-1, 1), yticks=[], xlabel="组内短睡眠比例")
        axes.xaxis.set_major_formatter(PercentFormatter(1, decimals=0))
    elif key in HEALTH:
        axes.plot(positions, values, color=GREEN, marker="o", lw=2.2)
        axes.set(ylim=(0, 0.65), xticks=list(positions), xticklabels=labels, ylabel="组内短睡眠比例")
        axes.yaxis.set_major_formatter(PercentFormatter(1, decimals=0))
        for index, value in enumerate(values):
            axes.annotate(f"{value:.1%}", (index, value), xytext=(0, 7),
                          textcoords="offset points", ha="center", fontsize=10)
    else:
        bars = axes.barh(positions, values, color=[(BLUE, YELLOW)[i % 2] for i in positions])
        axes.set(yticks=list(positions), yticklabels=labels, xlim=(0, 0.68), xlabel="组内短睡眠比例")
        axes.invert_yaxis()
        axes.xaxis.set_major_formatter(PercentFormatter(1, decimals=0))
        axes.bar_label(bars, labels=[f"{x:.1%}" for x in values], padding=4, fontsize=10)
    title = TITLES[key] + ("（千美元）" if key == "income" else "")
    axes.set_title(title, loc="left", fontweight="bold", fontsize=14, color=INK)
    axes.tick_params(axis="both", labelsize=9)
    axes.spines[["top", "right", "left"]].set_visible(False)
    figure.tight_layout(pad=0.85)
    figure.savefig(path, dpi=155)
    plt.close(figure)


def chart_sleep(path):
    counts = pd.read_csv(RESULTS / "sleep_hour_counts.csv")
    figure, axes = plt.subplots(figsize=(9, 4.15))
    axes.bar(counts.hours, counts.n, color=[YELLOW if hour < 7 else BLUE for hour in counts.hours])
    axes.set(xlabel="每天自报睡眠时长（小时）", ylabel="人数", xticks=range(1, 25, 2))
    axes.spines[["right", "top"]].set_visible(False)
    figure.tight_layout()
    figure.savefig(path, dpi=155)
    plt.close(figure)


def chart_ranking(frame, key, axis_label, path, signed=False):
    figure, axes = plt.subplots(figsize=(9.4, 5.05))
    values = frame[key]
    bars = axes.barh([TITLES[item] for item in frame.variable], values,
                     color=[(BLUE, YELLOW)[i % 2] for i in range(len(frame))])
    axes.invert_yaxis()
    axes.set_xlabel(axis_label)
    axes.margins(x=0.15)
    if signed:
        axes.axvline(0, color=MUTED, linewidth=0.8)
    axes.bar_label(bars, labels=[f"{value:+.2f}" if signed else f"{value:,.1f}" for value in values],
                   padding=4)
    axes.spines[["top", "right", "left"]].set_visible(False)
    figure.tight_layout()
    figure.savefig(path, dpi=155)
    plt.close(figure)


def chart_intervals(intervals, path):
    figure, axes = plt.subplots(figsize=(9.4, 5.05))
    estimates = intervals.difference_pp.to_numpy()
    bounds = np.vstack((estimates - intervals.ci95_lower_pp,
                        intervals.ci95_upper_pp - estimates))
    positions = np.arange(len(intervals))
    axes.axvline(0, color=MUTED, linestyle="--", linewidth=1)
    axes.errorbar(estimates, positions, xerr=bounds, fmt="o", color=BLUE,
                  ecolor=BLUE, capsize=4, markersize=6, linewidth=1.4)
    axes.set(yticks=positions, yticklabels=[TITLES[key] for key in intervals.variable],
             xlabel="模型估计的短睡眠概率差（百分点）")
    axes.invert_yaxis()
    axes.grid(axis="x", color="#e7edf3")
    axes.spines[["top", "right", "left"]].set_visible(False)
    figure.tight_layout()
    figure.savefig(path, dpi=155)
    plt.close(figure)


def chart_roc(roc, path):
    figure, axes = plt.subplots(figsize=(7.4, 4.95))
    axes.plot(roc.false_positive_rate, roc.true_positive_rate, color=BLUE, linewidth=2.7)
    axes.plot([0, 1], [0, 1], color=MUTED, linestyle="--", linewidth=1.2, label="随机排序")
    axes.set(xlim=(0, 1), ylim=(0, 1.02), xlabel="误报率", ylabel="检出率")
    axes.legend(frameon=False, loc="lower right")
    axes.grid(color="#e7edf3")
    axes.spines[["top", "right"]].set_visible(False)
    figure.tight_layout()
    figure.savefig(path, dpi=155)
    plt.close(figure)


def chart_pca(correlation, pca, path):
    figure = plt.figure(figsize=(12, 6.6), facecolor="#f6f6f0")
    figure.text(.07, .89, "三项健康指标，一个综合自评健康分数", fontsize=25, weight="bold", color=INK)
    figure.text(.17, .76, "两两相关系数", fontsize=17, weight="bold", color=INK)
    figure.text(.59, .76, "第一主成分载荷", fontsize=17, weight="bold", color=INK)
    matrix = figure.add_axes((.17, .32, .23, .42), frameon=False)
    matrix.imshow(np.where(np.eye(3, dtype=bool)[..., None], [0.09, 0.43, 0.40], [0.90, 0.91, 0.92]))
    labels = ["总体健康", "心理不佳天数", "身体不佳天数"]
    matrix.set_xticks(range(3), labels, fontsize=9)
    matrix.set_yticks(range(3), labels, fontsize=9)
    matrix.tick_params(length=0, pad=7)
    for boundary in (.5, 1.5):
        matrix.axvline(boundary, color=PAPER, linewidth=1.5)
        matrix.axhline(boundary, color=PAPER, linewidth=1.5)
    for i, first in enumerate(HEALTH):
        for j, second in enumerate(HEALTH):
            matrix.text(j, i, f"{correlation.at[first, second]:.2f}", ha="center", va="center",
                        fontsize=15, weight="bold", color=PAPER if i == j else INK)
    for y, key in zip((.65, .52, .39), HEALTH, strict=True):
        figure.text(.59, y, TITLES[key], fontsize=14, color=INK)
        figure.text(.93, y, f"{pca['pc1_loadings'][key]:.2f}", fontsize=16,
                    weight="bold", color=ORANGE, ha="right")
    figure.add_artist(plt.Line2D((.07, .93), (.22, .22), color="#cbd1d4", lw=1.2))
    figure.text(.07, .09, f"{pca['explained_variance'][0]:.1%}", fontsize=37, weight="bold", color=ORANGE)
    figure.text(.29, .135, "第一主成分解释的方差比例", fontsize=17, weight="bold", color=INK)
    figure.text(.29, .085, "第一主成分的方差 ÷ 三项标准化指标的总方差", fontsize=12, color=INK)
    figure.savefig(path, dpi=150)
    plt.close(figure)


def read(name, **kwargs):
    return pd.read_csv(RESULTS / name, **kwargs)


def link(slide, caption, url, y):
    box = textbox(slide, caption, 0.72, y, 11.9, .47, 19, BLUE)
    box.text_frame.paragraphs[0].runs[0].hyperlink.address = url


def build(folder):
    configure_plot_fonts()
    summaries = json.loads((RESULTS / "summary.json").read_text())
    pca = summaries["pca"]
    rates = read("sample_group_rates.csv", dtype={"group": str})
    correlation = read("health_correlations.csv", index_col=0)
    contrasts = read("adjusted_contrasts.csv")
    ranking = read("factor_fit_contribution.csv")
    intervals = read("adjusted_contrasts_ci.csv")
    health_ci = intervals.loc[intervals.variable.eq("health_pc")].iloc[0]
    checks = json.loads((RESULTS / "model_checks.json").read_text())
    tests = json.loads((RESULTS / "hypothesis_tests.json").read_text())
    asthma_ranking = read("asthma_factor_fit.csv").reset_index(drop=True)
    split_ranking = read("separate_health_factor_fit.csv").reset_index(drop=True)
    chart_intervals(intervals, folder / "intervals.png")
    chart_roc(read("held_out_roc.csv"), folder / "roc.png")
    expanded = read("expanded_contrasts_preview.csv", dtype={"level": str})
    health = contrasts.loc[contrasts.variable.eq("health_pc")].iloc[0]
    asthma = summaries["asthma_sensitivity"]
    asthma_comparison = read("asthma_sensitivity.csv").set_index("variable").loc["health_pc"]
    for key, rows in rates.groupby("variable", sort=False):
        chart_group(key, rows, folder / f"{key}.png")
    chart_sleep(folder / "sleep.png")
    figure, axes = plt.subplots(figsize=(7, 4.2))
    eta = np.linspace(-5, 5, 200)
    axes.plot(eta, 1/(1 + np.exp(-eta)), lw=3, color=BLUE)
    axes.scatter([0], [0.5], s=75, color=YELLOW, edgecolor=INK, zorder=3)
    axes.annotate("η = 0  →  p = 50%", (0, .5), xytext=(12, 18), textcoords="offset points")
    axes.set(xlabel="线性总分 η", ylabel="短睡眠概率 p", ylim=(0, 1.02))
    axes.yaxis.set_major_formatter(PercentFormatter(1, decimals=0))
    axes.spines[["top", "right"]].set_visible(False)
    axes.grid(alpha=.2)
    figure.tight_layout()
    figure.savefig(folder / "logit.png", dpi=155)
    plt.close(figure)
    chart_pca(correlation, pca, folder / "pca.png")
    chart_ranking(contrasts, "difference_pp", "模型估计的短睡眠概率差（百分点）",
                  folder / "contrasts.png", signed=True)
    chart_ranking(ranking, "log_likelihood_loss", "去掉整个因素后的对数似然下降量",
                  folder / "ranking.png")

    deck = Presentation()
    deck.slide_width, deck.slide_height = Inches(13.333), Inches(7.5)
    slide = slide_for(deck, "应用统计课程项目", "成年人短睡眠的相关因素分析")
    rule(slide, .73, 1.62, .84, YELLOW, .075)
    textbox(slide, "基于 2022 年 BRFSS 问卷数据", .73, 1.96, 6.7, .56, 24, BLUE, True)
    textbox(slide, "在 11 个因素中，哪一项与短睡眠的关联最强？", .73, 2.83, 6.3, 1.65, 30, INK, True)
    textbox(slide, "主成分分析  /  多因素逻辑回归", .73, 5.08, 6.5, .48, 19, MUTED)
    filled(slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(7.6), Inches(1.71),
                                  Inches(4.95), Inches(4.45)), "#EAF3FB")
    textbox(slide, f"{summaries['short_sleep_rate']:.1%}", 7.98, 2.17, 4.12, 1.1, 56, BLUE, True)
    textbox(slide, "受访者报告每天睡眠少于 7 小时", 8.04, 3.66, 3.95, .75, 20, INK)
    rule(slide, 8.04, 4.72, 3.95)
    textbox(slide, f"{summaries['analysis_rows']:,} 条完整记录", 8.04, 5.04, 4.0, .55, 18, MUTED)

    slide = slide_for(deck, "研究问题与流程", "从原始问卷到整项因素排名")
    textbox(slide, "先看样本差异，\n再用模型解释差异。", .73, 2.24, 4.4, 1.5, 30, BLUE, True)
    rule(slide, .74, 4.05, 1.15, YELLOW, .07)
    vertical_list(slide, [
        ("清洗数据", "处理缺失值，定义短睡眠。"),
        ("看各组比例", "逐项展示样本中的原始差异。"),
        ("合成健康分数", "PCA 概括三项自评健康指标。"),
        ("拟合模型并排名", "纳入 11 个因素，在同一批人上比较。"),
        ("补充分析", "加入当前哮喘，再单独查看心理、身体不佳天数。"),
    ], 5.25, 1.55, 7.2, .99)

    slide = slide_for(deck, "数据清洗", "每一步从上一步保留的记录中筛选")
    flow = read("sample_flow.csv")
    flow_names = {"raw": "CDC 原始记录", "sleep_hours": "睡眠时长", **TITLES}
    flow_counts = flow.set_index("field").remaining
    stages = [
        ("原始记录", flow_counts.at["raw"]),
        ("睡眠时长有效", flow_counts.at["sleep_hours"]),
        ("原有分析字段齐全", flow_counts.at["bmi"]),
        ("哮喘状态也有效", flow_counts.at["asthma"]),
    ]
    for index, (caption, count) in enumerate(stages):
        top = 1.71 + index * .97
        textbox(slide, caption, .75, top, 3.6, .35, 15, MUTED)
        textbox(slide, f"{count:,}", 4.15, top, 1.3, .37, 15, BLUE, True)
        rule(slide, .75, top+.44, 4.7 * count / flow_counts.at["raw"], BLUE, .115)
    textbox(slide, "睡眠如何编码？", 6.1, 1.78, 6.0, .55, 23, INK, True)
    textbox(slide, "少于 7 小时记为 1，其余记为 0。", 6.1, 2.51, 6.0, .43, 18, MUTED)
    source_image(slide, "analysis.py", 108, 110, 6.1, 3.16, 6.27)
    takeaway(slide, "同一条记录最多剔除一次。牙齿脱落字段不参与筛选。", 6.27, .59)

    slide = slide_for(deck, "描述统计", "样本里约三分之一报告短睡眠")
    picture(slide, folder / "sleep.png", .64, 1.76, 8.4)
    textbox(slide, f"{summaries['short_sleep_n']:,} 人", 9.4, 2.13, 3.2, .55, 27, BLUE, True)
    textbox(slide, f"占 {summaries['analysis_rows']:,} 条完整记录的 {summaries['short_sleep_rate']:.1%}。",
            9.4, 3.03, 3.0, 1.13, 20)
    textbox(slide, "黄色：少于 7 小时\n蓝色：7 小时及以上", 9.4, 4.52, 3.0, 1.09, 18, MUTED)

    for heading, keys in PANEL_PAGES:
        slide = slide_for(deck, "描述统计", heading)
        for index, key in enumerate(keys):
            x = .57 + (index % 2) * 6.17
            y = 1.39 + (index // 2) * 2.68
            picture(slide, folder / f"{key}.png", x, y, 6.02)
        if len(keys) == 3:
            textbox(slide, "读图方式", 7.0, 4.47, 4.9, .42, 18, BLUE, True)
            textbox(slide, "比例以各组人数为分母。BMI 和综合自评健康分数按样本四分位展示。哮喘会在后面单独做补充分析。",
                    7.0, 5.0, 5.0, 1.33, 17, MUTED)

    slide = slide_for(deck, "主成分分析", "三项自评健康指标之间有多相关？")
    table(slide, [
        ("比较的指标", "Pearson r"),
        ("总体健康与心理不佳天数", f"{correlation.at['general','mental']:.2f}"),
        ("总体健康与身体不佳天数", f"{correlation.at['general','physical']:.2f}"),
        ("心理不佳天数与身体不佳天数", f"{correlation.at['mental','physical']:.2f}"),
    ], 1.93, [4.63, 1.09], row_height=.63, size=15)
    textbox(slide, "先把每列换到同一个尺度，再求相关矩阵。", 6.8, 1.88, 5.8, .8, 17)
    source_image(slide, "analysis.py", 114, 116, 6.8, 3.0, 5.83)
    textbox(slide, "z =（原值 − 均值）÷ 标准差\n r = Σ（两项标准分的乘积）÷ (n − 1)",
            .72, 5.09, 11.9, .86, 18, BLUE, True)
    takeaway(slide, "例如，心理不佳天数越多，总体健康的自评分通常也越差。", 6.29, .56)

    bartlett = tests["bartlett"]
    slide = slide_for(deck, "假设检验｜Bartlett 球形检验", "三项健康指标彼此完全不相关吗？")
    test_steps(slide, [
        ("确定参数", "三项健康指标在总体中的相关矩阵 Ρ。"),
        ("原假设 H₀", "Ρ = I₃，即三对总体相关系数都为 0。"),
        ("备择假设 H₁", "Ρ ≠ I₃，至少一对总体相关系数不为 0。"),
        ("选择检验统计量", "T = −[n − 1 − (2k + 5) / 6] ln(det R)。H₀ 下近似服从 χ²，df = k(k − 1)/2。"),
        ("确定拒绝条件", f"α = {tests['alpha']:.2f}，做右尾检验。T > {bartlett['critical']:.3f}，或 p < 0.05，拒绝 H₀。"),
        ("代入样本值", f"n = {tests['n']:,}，k = {bartlett['variables']}，det R = {bartlett['det_correlation']:.4f}。T = {bartlett['statistic']:,.1f}，df = {bartlett['df']}，p < 0.001。"),
        ("得出结论", "拒绝 H₀。三项并非两两全无相关，可以进一步看 PCA 能概括多少共同信息。"),
    ])
    takeaway(slide, "样本相关非零支持进一步做 PCA；保留几个主成分还要看载荷和解释方差。", 6.56, .49)

    slide = slide_for(deck, "主成分分析", "怎么给每个人算综合自评健康分数")
    weights = pca["pc1_weights"]
    textbox(slide, "标准分 × 权重，再加总", .73, 1.82, 5.2, .56, 23, BLUE, True)
    for index, key in enumerate(HEALTH):
        top = 2.65 + index * .67
        textbox(slide, TITLES[key], .75, top, 4.0, .4, 19)
        textbox(slide, f"× {weights[key]:.3f}", 4.4, top, 1.22, .4, 18, BLUE, True)
        rule(slide, .74, top+.47, 4.8)
    textbox(slide, "最大特征值对应的向量给出权重。", 5.97, 1.84, 6.54, .56, 17)
    source_image(slide, "analysis.py", 117, 120, 5.97, 2.52, 6.65, extra=(136,))
    takeaway(slide, "三个标准分如果是 (0, 1, 0)，合成分数就是 0.494。", 6.23, .6)

    slide = slide_for(deck, "主成分分析", "载荷有多大，就表示与综合分数有多贴近")
    textbox(slide, "每项指标与综合分数的相关系数", .74, 1.69, 5.78, .43, 18, BLUE, True)
    for index, key in enumerate(HEALTH):
        top = 2.45 + index * .91
        value = pca["pc1_loadings"][key]
        textbox(slide, TITLES[key], .75, top, 3.83, .38, 16)
        textbox(slide, f"{value:.2f}", 4.81, top, .76, .37, 16, ORANGE, True)
        rule(slide, .75, top+.43, 4.46, "#E6EDF4", .12)
        rule(slide, .75, top+.43, 4.46*value, BLUE, .12)
    textbox(slide, "身体不佳天数怎么算？", 6.36, 1.71, 6.0, .54, 21, INK, True)
    textbox(slide, f"{weights['physical']:.3f} × √1.733 ≈ 0.82", 6.36, 2.54, 6.1, .6, 27, ORANGE, True)
    textbox(slide, "计算权重 × 第一主成分标准差", 6.36, 3.22, 6.1, .53, 17, MUTED)
    source_image(slide, "analysis.py", 121, 122, 6.36, 4.18, 6.15)

    slide = slide_for(deck, "主成分分析", "57.8% 是综合分数保留下来的方差比例")
    share = pca["explained_variance"][0]
    textbox(slide, f"{share:.1%}", .73, 1.65, 5.37, 1.28, 62, BLUE, True)
    rule(slide, .75, 3.03, 5.16, "#E7EEF5", .21)
    rule(slide, .75, 3.03, 5.16*share, BLUE, .21)
    textbox(slide, f"{3 * share:.3f} ÷ 3", .75, 3.7, 5.4, .59, 24, INK, True)
    textbox(slide, "合成分数的方差 ÷ 三项标准化指标的总方差", .75, 4.49, 5.22, .91, 17, MUTED)
    source_image(slide, "analysis.py", 121, 122, 6.45, 2.43, 6.02)
    textbox(slide, f"KMO = {pca['kmo']:.3f}；Bartlett 球形检验 p {pca['bartlett_p']}。",
            6.45, 4.48, 6.02, .58, 17, MUTED)
    takeaway(slide, "用一列概括三项自评健康指标，保留了略多于一半的样本差异。", 6.14, .61)

    slide = slide_for(deck, "主成分分析", "三项指标如何合成一个分数")
    picture(slide, folder / "pca.png", 1.75, 1.59, 9.75)

    slide = slide_for(deck, "逻辑回归", "从问卷的 0 和 1 到模型估计的概率")
    vertical_list(slide, [
        ("定义结果", "少于 7 小时记 1，至少 7 小时记 0。"),
        ("一起拟合", "综合健康分数与另外十个因素一起进入模型。"),
        ("做两次计算", "其他条件固定，只改一个因素，再把概率相减。"),
    ], .72, 1.67, 4.48, 1.38)
    source_image(slide, "analysis.py", 148, 152, 5.46, 2.23, 7.15)
    textbox(slide, "主模型保留全部类别。健康分数和 BMI 按连续数值使用。",
            5.47, 4.43, 7.13, .76, 17, MUTED)

    slide = slide_for(deck, "逻辑回归", "同一套系数，代入每个人自己的取值")
    textbox(slide, "先把每一项乘上系数", .72, 1.8, 6.3, .56, 22, BLUE, True)
    textbox(slide, "ηᵢ = β₀ + β₁xᵢ₁ + β₂xᵢ₂ + … + βₖxᵢₖ", .72, 2.56, 6.7, .61, 20)
    filled(slide.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, Inches(.80), Inches(3.36), Inches(.34), Inches(.55)), BLUE)
    textbox(slide, "再把总分换成概率", .72, 4.27, 6.3, .55, 22, BLUE, True)
    textbox(slide, "pᵢ = 1 / (1 + exp(−ηᵢ))", .72, 5.00, 6.65, .6, 22)
    picture(slide, folder / "logit.png", 7.05, 2.01, 5.5)
    textbox(slide, "同一套系数，用不同人的取值算出各自的短睡眠概率。", 7.08, 5.44, 5.36, .68, 15, MUTED)

    slide = slide_for(deck, "逻辑回归", "用真实的 0 和 1 求出系数")
    textbox(slide, "猜一套系数后，对照两种真实答案", .72, 1.72, 5.45, .74, 20, BLUE, True)
    table(slide, [("真实回答", "看模型给的概率"), ("1｜短睡眠", "p"), ("0｜非短睡眠", "1 − p")],
          2.58, [2.02, 2.53], row_height=.62, size=16)
    source_image(slide, "analysis.py", 152, 154, 5.54, 2.07, 6.97)
    textbox(slide, "反复调系数，使所有真实回答的总得分最高。", 5.55, 4.03, 6.88, .76, 18, MUTED)
    textbox(slide, "对数似然 ℓ(β) = Σᵢ [yᵢ log(pᵢ) + (1 − yᵢ) log(1 − pᵢ)]",
            .72, 5.26, 11.8, .57, 19, BLUE, True)
    takeaway(slide, "这一步叫最大似然估计，得到所有人共用的一套系数。", 6.26, .57)

    overall = tests["overall_logit"]
    slide = slide_for(deck, "假设检验｜主模型整体似然比检验", "11 个因素放在一起，能改善拟合吗？")
    test_steps(slide, [
        ("确定参数", "主逻辑回归中 11 个因素对应的 49 个斜率系数。"),
        ("原假设 H₀", "49 个斜率系数全为 0。模型只保留截距。"),
        ("备择假设 H₁", "至少一个斜率系数不为 0。"),
        ("选择检验统计量", "G² = 2 ×（完整模型对数似然 − 仅截距模型对数似然）。H₀ 下近似服从 χ²(49)。"),
        ("确定拒绝条件", f"α = {tests['alpha']:.2f}，做右尾检验。G² > {overall['critical']:.2f}，或 p < 0.05，拒绝 H₀。"),
        ("代入样本值", f"完整：{overall['full_log_likelihood']:,.2f}；仅截距：{overall['null_log_likelihood']:,.2f}。G² = {overall['statistic']:,.2f}，p < 0.001。"),
        ("得出结论", "拒绝 H₀。整体模型比仅截距模型更贴合样本的短睡眠回答。"),
    ])
    takeaway(slide, "整体检验回答「这些因素合起来有没有关联」；后面再比较各因素的贡献。", 6.56, .49)

    slide = slide_for(deck, "逻辑回归", "固定其他条件，只改变健康分数")
    textbox(slide, f"{health.baseline_probability:.2%}", .75, 1.87, 3.65, .8, 37, BLUE, True)
    textbox(slide, "健康分数第 25 百分位", .77, 2.83, 3.5, .45, 16, MUTED)
    arrow(slide, 4.07, 2.31, .44)
    textbox(slide, f"{health.comparison_probability:.2%}", 4.98, 1.87, 3.55, .8, 37, BLUE, True)
    textbox(slide, "健康分数第 75 百分位", 5.0, 2.83, 3.56, .45, 16, MUTED)
    textbox(slide, f"{health.difference_pp:+.2f}", 9.3, 1.87, 3.2, .8, 37, ORANGE, True)
    textbox(slide, "个百分点", 9.34, 2.83, 2.8, .45, 16, MUTED)
    rule(slide, .75, 3.56, 11.85)
    source_image(slide, "analysis.py", 174, 177, .75, 3.92, 8.7)
    textbox(slide, "两次计算使用同一套系数。年龄、就业等其他条件固定。", .75, 6.39, 11.8, .38, 16, MUTED)

    slide = slide_for(deck, "从组别比较到因素排名", "开始时，每个因素先展示一对比较")
    picture(slide, folder / "contrasts.png", .66, 1.58, 9.1)
    textbox(slide, "例如，就业有 8 类，图上只展示「无法工作 vs. 受薪就业」。",
            9.95, 2.04, 2.75, 1.62, 19)
    textbox(slide, "如果展开全部类别，哪一对差得最多会变吗？", 9.95, 4.2, 2.75, 1.54, 20, BLUE, True)

    slide = slide_for(deck, "从组别比较到因素排名", "展开组别后，最大差距变了")
    child = expanded.loc[expanded.variable.eq("children")].set_index("level")
    table(slide, [("在其他条件相同时，比较", "短睡眠概率估计差"),
                  ("2 个未成年儿童 vs. 0 个", f"{child.at['2', 'difference_pp']:+.2f} 个百分点"),
                  ("3 个及以上未成年儿童 vs. 0 个", f"{child.at['3+', 'difference_pp']:+.2f} 个百分点"),
                  ("健康分数 P75 vs. P25", f"{health.difference_pp:+.2f} 个百分点")],
          1.83, [7.5, 4.3], row_height=.59, size=19)
    textbox(slide, "三项估计来自同一个模型。扩大比较范围后，3 个及以上孩子对 0 个的差值超过了健康分数。",
            .72, 4.52, 11.8, .99, 21)
    textbox(slide, "所以改用整项比较：每次拿掉一个完整因素，再看模型拟合变差多少。",
            .72, 5.71, 11.8, .59, 22, BLUE, True)
    link(slide, "查看所有类别的展开图",
         "https://github.com/yuesiwang-del/brfss-short-sleep/blob/main/results/expanded_contrasts_preview.png",
         6.48)

    slide = slide_for(deck, "主结果｜整项因素排名", "去掉谁后，模型和问卷答案最不吻合？")
    vertical_list(slide, [
        ("先拟合完整模型", "同一批 299,943 人，纳入 11 项。"),
        ("拿掉一个完整因素", "例如就业的全部类别一起移除。"),
        ("重拟合，比较差距", "用同一批人重新估计剩余系数。"),
    ], .72, 1.73, 5.11, 1.19)
    source_image(slide, "factor_importance.py", 22, 24, 5.9, 2.38, 6.7)
    textbox(slide, "拟合损失 = 完整模型对数似然 − 去掉该因素后的对数似然",
            .72, 5.45, 11.8, .54, 19, BLUE, True)
    takeaway(slide, "拟合掉得最多的，就是在同时考虑其他因素后贡献最大的那项。", 6.28, .56)

    slide = slide_for(deck, "主结果｜整项因素排名", "综合自评健康分数排第一")
    picture(slide, folder / "ranking.png", .64, 1.58, 9.55)
    textbox(slide, f"{ranking.iloc[0].log_likelihood_loss:,.1f}", 10.33, 2.09, 2.9, .68, 27, BLUE, True)
    textbox(slide, "拿掉综合健康分数后的拟合损失。年龄第二，教育程度第三。",
            10.33, 3.18, 2.65, 1.98, 18)

    slide = slide_for(deck, "结果精度", "估计差有多精确？看 95% 置信区间")
    picture(slide, folder / "intervals.png", .62, 1.61, 8.9)
    textbox(slide, "健康分数 P75 对 P25", 9.76, 1.88, 3.0, .75, 19, BLUE, True)
    textbox(slide, f"+{health_ci.difference_pp:.2f} 个百分点", 9.76, 2.67, 3.0, .66, 21, INK, True)
    textbox(slide, f"95% 区间：{health_ci.ci95_lower_pp:.2f} 至 {health_ci.ci95_upper_pp:.2f} 个百分点",
            9.76, 3.47, 3.0, 1.13, 17)
    textbox(slide, "点是估计差，横线是区间。区间越窄，估计越精确。", 9.76, 4.8, 3.0, 1.05, 16, MUTED)
    textbox(slide, "区间根据普通逻辑回归的系数不确定性计算，分数和比较条件视为固定。",
            .72, 6.68, 11.8, .32, 13, MUTED)

    slide = slide_for(deck, "模型检查", "AUC 衡量模型能否区分短睡眠和非短睡眠")
    picture(slide, folder / "roc.png", .69, 1.7, 7.45)
    textbox(slide, f"AUC  {checks['roc_auc']:.3f}", 8.41, 2.01, 4.18, .71, 32, BLUE, True)
    textbox(slide, f"测试集：{checks['test_rows']:,} 人。模型和 PCA 都只用另外 80% 的记录训练。",
            8.41, 3.03, 4.12, 1.25, 17)
    textbox(slide, "随机抽一位短睡眠者和一位非短睡眠者，AUC 反映模型把前者排在更高风险的能力。",
            8.41, 4.49, 4.12, 1.6, 17, MUTED)
    textbox(slide, "0.50 对应随机排序。AUC 衡量整个模型的区分度；整项因素排名依据拟合损失。",
            .72, 6.79, 11.8, .30, 13, MUTED)

    slide = slide_for(deck, "补充分析｜哮喘", "加入哮喘后，综合健康仍排第一")
    picture(slide, folder / "asthma.png", .65, 2.01, 6.40)
    asthma_ranks = asthma_ranking.set_index("variable")
    asthma_rank = asthma_ranking.index[asthma_ranking.variable.eq("asthma")].item() + 1
    textbox(slide, "用同一批人和同一套整项排名方法", 7.42, 1.93, 5.24, .58, 18, BLUE, True)
    table(slide, [("拿掉哪个因素", "拟合损失"),
                  ("综合健康分数（第 1）", f"{asthma_ranks.at['health_pc','log_likelihood_loss']:,.1f}"),
                  ("年龄组（第 2）", f"{asthma_ranks.at['age','log_likelihood_loss']:,.1f}"),
                  (f"当前哮喘（第 {asthma_rank}）", f"{asthma_ranks.at['asthma','log_likelihood_loss']:,.1f}")],
          2.69, [3.13, 1.91], row_height=.44, size=14, x=7.43)
    textbox(slide, f"固定其他因素，有哮喘对无哮喘的估计差为 {asthma['adjusted_difference_pp']:+.2f} 个百分点。",
             .72, 5.31, 11.82, .43, 17)
    textbox(slide, f"健康分数 P75 对 P25 的估计差由 {asthma_comparison.difference_pp_primary:.2f} 变为 "
            f"{asthma_comparison.difference_pp_with_asthma:.2f} 个百分点。", .72, 6.02, 11.8, .54, 17, MUTED)

    slide = slide_for(deck, "补充分析｜拆开健康指标", "拆开后，心理不佳天数的关联比身体更强")
    split = read("separate_health_contrasts.csv").set_index("variable")
    separate_ranks = split_ranking.loc[split_ranking.variable.ne("health_block")].reset_index(drop=True)
    rank_details = separate_ranks.set_index("variable")
    table(slide, [("健康指标", "分别比较 10 天对 0 天", "拿掉后的拟合损失", "13 项中的排名"), *[
        (TITLES[key], f"{split.at[key,'difference_pp']:+.2f} 个百分点",
         f"{rank_details.at[key,'log_likelihood_loss']:,.1f}",
         f"第 {separate_ranks.index[separate_ranks.variable.eq(key)].item()+1}")
        for key in ("mental", "physical")
    ]], 2.2, [3.40, 3.5, 2.8, 2.1], row_height=.59, size=16)
    textbox(slide, "同一批人、同样的其他十项因素。用总体健康、心理不佳天数、身体不佳天数替换综合分数。",
            .72, 4.32, 11.8, .85, 20)
    block = split_ranking.set_index("variable").loc["health_block", "log_likelihood_loss"]
    takeaway(slide, f"把三项健康指标作为一组一起拿掉，拟合损失为 {block:,.1f}，仍大于拿掉其他任何一项。",
             6.12, .62)

    slide = slide_for(deck, "结论与局限", "同时考虑其他因素后，综合健康的关联最突出")
    textbox(slide, "第 1", .72, 1.84, 3.6, 1.02, 51, BLUE, True)
    textbox(slide, "综合自评健康分数", .73, 3.12, 4.27, .61, 25, INK, True)
    textbox(slide, "拿掉后，主模型的拟合变差最多。", .73, 4.08, 4.05, .97, 18, MUTED)
    vertical_list(slide, [
        ("具体差距：+6.19 个百分点", "比较健康分数 P75 和 P25，固定其他条件。"),
        ("加入当前哮喘", "按相同的整项排名口径，综合健康仍排第一。"),
        ("拆开三项健康指标", "心理不佳天数排第一；合看三项，健康这一组仍最突出。"),
    ], 5.13, 1.83, 7.35, 1.21)
    takeaway(slide, "健康和睡眠是同一次自报调查，结果描述样本关联。", 6.13, .64)

    slide = slide_for(deck, "资料来源", "数据、课件与可复现材料")
    link(slide, "CDC 2022 年 BRFSS 数据与文档", "https://www.cdc.gov/brfss/annual_data/annual_2022.html", 2.01)
    link(slide, "CDC 短睡眠指标定义", "https://www.cdc.gov/cdi/indicator-definitions/sleep.html", 2.74)
    link(slide, "项目代码与完整结果", "https://github.com/yuesiwang-del/brfss-short-sleep", 3.47)
    textbox(slide, "课程课件：Chap M12 主成分分析、Chap 11 §11-10 逻辑回归。", .72, 4.49, 11.8, .92, 20)

    slide = slide_for(deck, "参考表", "数据筛选的逐步人数")
    table(slide, [("筛选字段", "本步剔除", "本步剩余"), *[
        (flow_names[row.field], f"{row.excluded:,}" if row.field != "raw" else "—", f"{row.remaining:,}")
        for row in flow.itertuples()
    ]], 1.53, [5.6, 3.1, 3.1], row_height=.29, size=13)

    add_reference_tables(deck, contrasts)
    deck.save(ROOT / "short_sleep_presentation_zh.pptx")


def add_reference_tables(deck, contrasts):
    slide = slide_for(deck, "参考表", "主模型中各因素的代表性概率差")
    rows = [("因素", "参照", "比较值", "差值（百分点）")]
    for item in contrasts.itertuples():
        reference, comparison = ("P25", "P75") if item.variable in {"bmi", "health_pc"} else (
            cn_level(item.variable, item.baseline), cn_level(item.variable, item.comparison))
        rows.append((TITLES[item.variable], reference, comparison, f"{item.difference_pp:+.2f}"))
    table(slide, rows, 1.63, [3.6, 3.1, 3.1, 2.0], row_height=.40, size=15)
    link(slide, "所有类别的比较数值", "https://github.com/yuesiwang-del/brfss-short-sleep/blob/main/results/expanded_contrasts_preview.csv", 6.55)

    coef = read("model_coefficients.csv", index_col=0)
    levels = {"children": ["0", "1", "2", "3+"], **CATEGORIES}
    seen = {}
    for term in coef.index:
        if term.startswith("C("):
            key, value = term[2:-1].split(")[T.", 1)
            seen.setdefault(key, set()).add(value)
    baseline = {key: next(iter(set(levels[key]) - active)) for key, active in seen.items()}
    rows = []
    for term, row in coef.iterrows():
        if term == "Intercept":
            factor, value, reference = "截距", "基准对数优势", "—"
        elif term.startswith("C("):
            key, value = term[2:-1].split(")[T.", 1)
            factor, value, reference = TITLES[key], cn_level(key, value), cn_level(key, baseline[key])
        else:
            factor, value, reference = TITLES[term], "增加一个单位", "—"
        rows.append((factor, value, reference, f"{row.coefficient:+.3f}", f"{row.odds_ratio:.3f}"))
    for start in range(0, len(rows), 13):
        slide = slide_for(deck, "参考表", f"主回归系数（第 {start+1}–{min(start+13, len(rows))} 项）")
        table(slide, [("因素", "类别或单位", "参照类别", "系数 β", "exp(β)"), *rows[start:start+13]],
              1.68, [2.65, 3.6, 3.05, 1.25, 1.25], row_height=.35, size=14)
        textbox(slide, "对比较项，exp(β) 是优势比；对截距，exp(β) 是基准优势。", .72, 6.78, 11.8, .34, 13, MUTED)


if __name__ == "__main__":
    with TemporaryDirectory() as temp:
        build(Path(temp))
