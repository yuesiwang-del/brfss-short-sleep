"""Build the Chinese course presentation from the published analysis outputs."""

import json
import hashlib
from pathlib import Path
from tempfile import TemporaryDirectory

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager, mathtext
from matplotlib.ticker import PercentFormatter
import numpy as np
import pandas as pd
from PIL import Image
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
DESCRIPTIVE_PLOTS = {
    "children": ("未成年子女数量与短睡眠率",
                 "家庭有 3 名及以上未成年子女的受访者中，短睡眠率为 42.2%；无未成年子女组为 30.7%。"),
    "age": ("不同年龄组的短睡眠率",
            "35–39 岁组的短睡眠率为 40.2%，80 岁及以上组为 21.4%。各点对应问卷年龄组。"),
    "general": ("自评总体健康分层的短睡眠率",
                "自评总体健康由极好至差，组内短睡眠率由 25.5% 升至 50.8%。"),
}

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
    east_asian.set("typeface", font)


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


def panel(slide, x, y, width, height, shade="#EAF2FA", accent=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y),
                                  Inches(width), Inches(height))
    filled(shape, shade)
    if accent is not None:
        rule(slide, x, y, .045, accent, height)


def slide_for(deck, section, title):
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color(PAPER)
    slide.shapes.add_picture(str(HEADER), 0, 0, width=deck.slide_width)
    filled(slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(0.554), deck.slide_width, Inches(0.035)), "#ffde31")
    if title:
        textbox(slide, title, .65, .76, 12.0, .61, 28, INK, True)
        rule(slide, .65, 1.39, 12.03, "#BCCFE5")
    rule(slide, .65, 7.02, 12.03, "#D8E1EB")
    textbox(slide, f"BRFSS 2022  /  {len(deck.slides):02d}", 0.65, 7.13, 5, 0.21, 9, MUTED)
    textbox(slide, section, 10.0, 7.13, 2.75, 0.21, 9, MUTED)
    return slide


def rule(slide, x, y, width, shade="#D8E1EB", height=.024):
    filled(slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y),
                                  Inches(width), Inches(height)), shade)


def equation(slide, folder, tex, x, y, size=23, max_width=11.8):
    key = hashlib.sha256(f"{size}:{tex}".encode()).hexdigest()[:14]
    path = folder / f"math_{key}.png"
    if not path.exists():
        with matplotlib.rc_context({"mathtext.fontset": "stix", "savefig.transparent": True}):
            mathtext.math_to_image(f"${tex}$", path, prop=font_manager.FontProperties(size=size),
                                   dpi=240, color=INK)
    with Image.open(path) as image:
        width = min(max_width, image.width / 240)
    picture(slide, path, x, y, width)


def note(slide, value, y=6.36):
    panel(slide, .73, y-.06, 11.8, .55, accent=BLUE)
    textbox(slide, value, .86, y+.015, 11.52, .44, 15, INK)


def vertical_list(slide, items, x, y, width, spacing):
    for index, (title, detail) in enumerate(items, 1):
        top = y + (index - 1) * spacing
        panel(slide, x+.55, top-.045, width-.51, spacing-.075,
              "#EAF2FA" if index % 2 else "#F1F5FA", BLUE)
        panel(slide, x, top, .44, .34, "#254B78")
        textbox(slide, f"{index:02d}", x+.055, top+.014, .36, .32, 14, PAPER, True)
        textbox(slide, title, x+.62, top, width-.63, .40, 18, INK, True)
        textbox(slide, detail, x+.62, top+.43, width-.63, spacing-.46, 15, MUTED)
        if index < len(items):
            rule(slide, x+.62, top+spacing-.05, width-.65)


def test_steps(slide, steps, folder):
    for index, (label, detail) in enumerate(steps):
        column = 0 if index < 4 else 1
        row = index if column == 0 else index - 4
        x = .72 if column == 0 else 6.89
        y = 1.62 + row * 1.24
        panel(slide, x+.47, y-.05, 5.26, 1.18, "#EAF2FA" if index % 2 == 0 else "#F2F6FA")
        panel(slide, x, y, .44, .33, "#254B78")
        textbox(slide, f"{index + 1:02d}", x+.05, y+.005, .36, .32, 14, PAPER, True)
        textbox(slide, label, x + .53, y, 5.04, .39, 18, INK, True)
        if isinstance(detail, tuple):
            expression, caption = detail
            equation(slide, folder, expression, x + .54, y + .45, 17, 5.0)
            textbox(slide, caption, x + .53, y + .87, 5.04, .38, 13, MUTED)
        else:
            textbox(slide, detail, x + .53, y + .44, 5.04, .70, 15, MUTED)
        if row < (3 if column == 0 else 2):
            rule(slide, x + .53, y + 1.18, 5.04)


def source_image(slide, filename, first, last, x, y, width, extra=()):
    path = ROOT / "assets" / "github" / f"{Path(filename).stem}_{first}_{last}.png"
    with Image.open(path) as screenshot:
        height = width * screenshot.height / screenshot.width
    panel(slide, x-.035, y-.045, width+.07, height+.09, "#254B78")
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
    figure, axes = plt.subplots(figsize=(8.3, 4.15))
    values = rows.short_sleep_rate.to_numpy()
    labels = [cn_level(key, item) for item in rows.group]
    positions = range(len(rows))
    if key == "asthma":
        axes.plot(values, [0, 0], color="#aebbc8", lw=3, zorder=1)
        axes.scatter(values, [0, 0], color=[GREEN, ORANGE], s=60, zorder=3)
        for index, (label, value) in enumerate(zip(labels, values, strict=True)):
            axes.annotate(f"{label}  {value:.1%}", (value, 0),
                          xytext=(0, 13 if index == 0 else -20), textcoords="offset points",
                          ha="center", fontsize=12)
        axes.set(xlim=(0, 0.65), ylim=(-1, 1), yticks=[], xlabel="组内短睡眠率")
        axes.xaxis.set_major_formatter(PercentFormatter(1, decimals=0))
    elif key == "age":
        axes.plot(positions, values, color=BLUE, marker="o", lw=2.4)
        axes.set(ylim=(0.16, .46), xticks=list(positions), xticklabels=labels, ylabel="组内短睡眠率")
        axes.tick_params(axis="x", rotation=32)
        axes.yaxis.set_major_formatter(PercentFormatter(1, decimals=0))
        for index in (0, 3, 9, 12):
            value = values[index]
            axes.annotate(f"{value:.1%}", (index, value), xytext=(0, 9),
                          textcoords="offset points", ha="center", fontsize=10, color=INK)
        axes.grid(axis="y", color="#e6edf4")
    elif key == "general":
        axes.scatter(values, list(positions), color=BLUE, s=80, zorder=3)
        axes.set(yticks=list(positions), yticklabels=labels, xlabel="组内短睡眠率", xlim=(.15,.62))
        axes.invert_yaxis()
        axes.xaxis.set_major_formatter(PercentFormatter(1, decimals=0))
        axes.grid(axis="x", color="#e6edf4")
        for index, value in enumerate(values):
            axes.annotate(f"{value:.1%}", (value, index), xytext=(9, 0),
                          textcoords="offset points", va="center", fontsize=11, color=INK)
    else:
        bars = axes.barh(positions, values, color=[(BLUE, YELLOW)[i % 2] for i in positions])
        axes.set(yticks=list(positions), yticklabels=labels, xlim=(0, .55), xlabel="组内短睡眠率")
        axes.invert_yaxis()
        axes.xaxis.set_major_formatter(PercentFormatter(1, decimals=0))
        axes.bar_label(bars, labels=[f"{value:.1%}" for value in values], padding=6, fontsize=11)
    axes.tick_params(axis="both", labelsize=10)
    axes.spines[["top", "right", "left"]].set_visible(False)
    figure.tight_layout(pad=0.85)
    figure.savefig(path, dpi=170)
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
    for key in [*DESCRIPTIVE_PLOTS, "asthma"]:
        chart_group(key, rates.loc[rates.variable.eq(key)], folder / f"{key}.png")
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
    slide = slide_for(deck, "应用统计课程汇报", "")
    panel(slide, 1.03, 1.66, 2.75, .44, "#254B78")
    textbox(slide, "应用统计课程研究汇报", 1.14, 1.70, 2.59, .34, 16, PAPER, True)
    textbox(slide, "成年人短睡眠的相关因素分析", 1.0, 2.47, 11.4, .76, 37, BLUE, True, "Noto Serif CJK SC")
    textbox(slide, "基于 2022 年 BRFSS 调查数据的横断面分析", 1.01, 3.43, 11.3, .60, 23, MUTED)
    rule(slide, 1.03, 4.65, 11.25, "#D4DEE8")
    panel(slide, 1.03, 4.93, 7.23, .52, "#FFDE31")
    textbox(slide, "主成分分析  ·  多变量二元逻辑回归  ·  敏感性分析", 1.14, 5.00, 7.01, .39, 16, INK, True)

    slide = slide_for(deck, "研究设计", "汇报提纲")
    vertical_list(slide, [
        ("研究设计与样本构建", "研究对象、纳排规则与结局变量定义"),
        ("描述性统计", "睡眠时长分布与代表性分层结果"),
        ("主成分分析与统计推断", "相关矩阵、Bartlett 球形检验与健康综合指标"),
        ("多变量二元逻辑回归", "模型估计、整体检验、变量贡献与判别能力"),
        ("敏感性分析与研究局限", "哮喘调整、替代健康指标与结果解读"),
    ], .82, 1.62, 11.45, .96)

    slide = slide_for(deck, "研究设计与数据", "数据预处理与完整案例样本构建")
    flow = read("sample_flow.csv")
    flow_names = {"raw": "CDC 原始记录", "sleep_hours": "睡眠时长", **TITLES}
    flow_counts = flow.set_index("field").remaining
    stages = [
        ("原始数据", flow_counts.at["raw"]),
        ("睡眠时长有效", flow_counts.at["sleep_hours"]),
        ("字段齐全", flow_counts.at["asthma"]),
    ]
    for index, (caption, count) in enumerate(stages):
        top = 1.78 + index * 1.22
        panel(slide, .68, top-.16, 4.92, .94,
              "#FFF4C7" if index == 2 else "#EAF2FA", "#FFDE31" if index == 2 else BLUE)
        textbox(slide, caption, .75, top, 3.6, .35, 16, MUTED)
        textbox(slide, f"{count:,}", 4.21, top, 1.3, .37, 17, BLUE, True)
        rule(slide, .75, top+.53, 4.7 * count / flow_counts.at["raw"], BLUE, .105)
    textbox(slide, "完整案例筛选代码", 5.85, 1.69, 6.5, .45, 20, INK, True)
    source_image(slide, "analysis.py", 101, 108, 5.85, 2.34, 6.65)
    retained = flow_counts.at["asthma"] / flow_counts.at["raw"]
    table(slide, [("完整案例筛选", "结果"),
                  ("睡眠时长无效", f"{flow_counts.at['raw'] - flow_counts.at['sleep_hours']:,}"),
                  ("其他分析字段缺失或无效", f"{flow_counts.at['sleep_hours'] - flow_counts.at['asthma']:,}"),
                  ("原始样本保留率", f"{retained:.1%}")],
          4.3, [4.8, 1.85], row_height=.34, size=13, x=5.85)
    note(slide, "按分析字段逐一排除缺失或无效记录；最终样本含有效哮喘状态，适用于主分析与敏感性分析。")

    slide = slide_for(deck, "描述性统计", "睡眠时长分布与二元结局定义")
    picture(slide, folder / "sleep.png", .61, 1.63, 7.16)
    panel(slide, 7.84, 1.66, 4.85, 3.1, accent=BLUE)
    table(slide, [("结局", "频数", "比例"),
                  ("短睡眠", f"{summaries['short_sleep_n']:,}", f"{summaries['short_sleep_rate']:.1%}"),
                  ("非短睡眠", f"{summaries['analysis_rows']-summaries['short_sleep_n']:,}",
                   f"{1-summaries['short_sleep_rate']:.1%}")],
          1.77, [1.73, 1.56, 1.33], row_height=.44, size=14, x=7.95)
    equation(slide, folder, r"Y_i=\mathbf{1}\{S_i<7\}", 8.07, 3.41, 23, 4.30)
    textbox(slide, "Sᵢ 为第 i 名受访者每 24 小时的自报睡眠时长。", 7.98, 4.06, 4.52, .64, 15)
    source_image(slide, "analysis.py", 392, 396, .77, 5.05, 7.60)
    textbox(slide, "黄色表示少于 7 小时；蓝色表示 7 小时及以上。", 8.02, 5.54, 4.46, .74, 15, MUTED)

    for key, (heading, detail) in DESCRIPTIVE_PLOTS.items():
        slide = slide_for(deck, "描述性统计", heading)
        picture(slide, folder / f"{key}.png", .72, 1.50, 7.73)
        panel(slide, 8.62, 1.68, 4.02, 3.33, accent=BLUE)
        textbox(slide, "分层比较", 8.76, 1.91, 3.8, .41, 19, BLUE, True)
        rule(slide, 8.79, 2.40, 3.59, "#C2D6EA")
        textbox(slide, detail, 8.76, 2.62, 3.77, 1.70, 18)
        source_image(slide, "analysis.py", 220, 221, .77, 5.52, 8.12)
        panel(slide, 9.02, 5.62, 3.62, .67, "#FFF4C7", "#FFDE31")
        textbox(slide, "未加权组内比例", 9.14, 5.77, 3.37, .38, 15, INK)

    slide = slide_for(deck, "描述性统计", "分层描述性统计汇总")
    children = rates.loc[rates.variable.eq("children")].set_index("group").short_sleep_rate
    age = rates.loc[rates.variable.eq("age")].set_index("group").short_sleep_rate
    general = rates.loc[rates.variable.eq("general")].set_index("group").short_sleep_rate
    rows = [
        ("未成年子女数", "无子女 vs. 3 名及以上", f"{children.at['0']:.1%} vs. {children.at['3+']:.1%}"),
        ("年龄", "35–39 岁 vs. ≥80 岁", f"{age.at['35–39']:.1%} vs. {age.at['80+']:.1%}"),
        ("自评总体健康", "极好 vs. 差", f"{general.at['Excellent']:.1%} vs. {general.at['Poor']:.1%}"),
    ]
    table(slide, [("分层变量", "代表性比较", "组内短睡眠率"), *rows],
          1.81, [3.48, 4.20, 4.02], row_height=.62, size=18)
    panel(slide, .72, 4.47, 11.8, 1.31, accent=BLUE)
    textbox(slide, "组内比例估计", 3.15, 4.64, 8.9, .36, 16, BLUE, True)
    textbox(slide, "按分层变量分别汇总，分母为该组的有效受访者人数。", 3.15, 5.10, 8.9, .38, 15)
    equation(slide, folder, r"\widehat{p}_{g}=\frac{\sum_{i\in g}Y_i}{n_g}", .78, 4.73, 25)
    note(slide, "上述差异未经协变量调整；后续使用多变量逻辑回归估计调整后的关联。")

    slide = slide_for(deck, "主成分分析", "变量标准化与 Pearson 相关矩阵")
    table(slide, [
        ("指标组合", "Pearson r"),
        ("总体健康与心理不佳天数", f"{correlation.at['general','mental']:.2f}"),
        ("总体健康与身体不佳天数", f"{correlation.at['general','physical']:.2f}"),
        ("心理与身体不佳天数", f"{correlation.at['mental','physical']:.2f}"),
    ], 2.10, [4.65, 1.16], row_height=.59, size=16)
    textbox(slide, "标准化变换与样本相关系数", 6.78, 1.84, 5.7, .50, 20, INK, True)
    equation(slide, folder, r"z_{ij}=\frac{x_{ij}-\bar{x}_j}{s_j}", 6.81, 2.56, 23, 5.6)
    equation(slide, folder, r"r_{jk}=\frac{1}{n-1}\sum_{i=1}^{n}z_{ij}z_{ik}", 6.81, 3.51, 23, 5.6)
    source_image(slide, "analysis.py", 114, 116, 6.78, 4.71, 5.79)
    note(slide, "三项指标按同向编码处理，数值较高对应较差的自评健康状况。")

    bartlett = tests["bartlett"]
    slide = slide_for(deck, "假设检验｜七步法", "Bartlett 球形检验")
    test_steps(slide, [
        ("待检验参数", "三项标准化健康指标的总体相关矩阵。"),
        ("原假设", (r"H_0:\ \mathbf{P}=\mathbf{I}_3", "全部非对角总体相关系数为零。")),
        ("备择假设", (r"H_1:\ \mathbf{P}\ne\mathbf{I}_3", "至少一对指标的总体相关系数非零。")),
        ("检验统计量", (r"T=-\left[n-1-\frac{2k+5}{6}\right]\ln|\mathbf{R}|",
                        "R 为样本相关矩阵；在原假设下近似服从卡方分布，自由度为 3。")),
        ("拒绝域", (rf"T>{bartlett['critical']:.3f}", "右尾检验，显著性水平 α = 0.05。")),
        ("样本计算", f"n = {tests['n']:,}，k = {bartlett['variables']}，|R| = {bartlett['det_correlation']:.4f}，"
                     f"T = {bartlett['statistic']:,.1f}，p < 0.001。"),
        ("统计结论", "拒绝原假设。相关矩阵有可供主成分分析利用的非零相关结构。"),
    ], folder)
    textbox(slide, f"KMO = {pca['kmo']:.3f}。保留主成分的数量结合载荷、方差贡献率与可解释性判定。",
            7.42, 5.55, 5.1, .72, 14, MUTED)

    slide = slide_for(deck, "主成分分析", "特征分解与第一主成分得分")
    panel(slide, .70, 1.63, 5.44, 3.63, accent=BLUE)
    weights = pca["pc1_weights"]
    equation(slide, folder, r"\mathbf{R}\mathbf{v}_1=\lambda_1\mathbf{v}_1", .76, 1.85, 25, 5.12)
    equation(slide, folder, rf"s_i={weights['general']:.3f}z_{{i1}}+{weights['mental']:.3f}z_{{i2}}+{weights['physical']:.3f}z_{{i3}}",
             .76, 3.01, 23, 5.12)
    textbox(slide, "三项依次为自评总体健康、心理健康不佳天数和身体健康不佳天数。", .76, 4.11, 5.14, .92, 17)
    source_image(slide, "analysis.py", 117, 120, 5.97, 2.29, 6.65, extra=(136,))
    note(slide, "最大特征值对应的单位特征向量给出得分权重；综合分数越高表示自评健康状况越差。")

    slide = slide_for(deck, "主成分分析", "第一主成分载荷与指标解释")
    panel(slide, 6.40, 1.73, 6.32, 4.18, accent=BLUE)
    table(slide, [("健康指标", "PC1 载荷"), *[
        (TITLES[key], f"{pca['pc1_loadings'][key]:.2f}") for key in HEALTH
    ]], 1.95, [4.40, 1.27], row_height=.63, size=17)
    equation(slide, folder, r"\ell_{j1}=\operatorname{corr}(Z_j,S)=\sqrt{\lambda_1}\,v_{j1}",
             6.52, 1.99, 22, 6.04)
    equation(slide, folder, rf"\ell_{{31}}\approx{weights['physical']:.3f}\sqrt{{1.733}}\approx0.82",
             6.54, 3.12, 22, 6.01)
    source_image(slide, "analysis.py", 121, 122, 6.52, 4.27, 6.05)
    note(slide, "载荷衡量原始指标与第一主成分得分的相关性，表中三项载荷均为正。")

    slide = slide_for(deck, "主成分分析", "方差贡献率与主成分保留")
    panel(slide, .67, 1.77, 5.62, 3.57, accent=BLUE)
    share = pca["explained_variance"][0]
    equation(slide, folder, rf"\mathrm{{EVR}}_1=\frac{{\lambda_1}}{{\sum_{{j=1}}^{{3}}\lambda_j}}"
             rf"\approx\frac{{{3*share:.3f}}}{{3}}={share:.1%}".replace("%", r"\%"),
             .76, 2.04, 25, 6.12)
    textbox(slide, "总方差为 3，因为三个输入经标准化后，样本方差均为 1。", .75, 3.52, 5.34, 1.11, 18)
    source_image(slide, "analysis.py", 121, 122, 6.52, 2.43, 6.02)
    textbox(slide, "第一主成分解释 57.8% 的总方差；结合载荷与解释性，主模型保留 PC1。",
            6.51, 4.18, 6.04, 1.02, 18)
    note(slide, "保留单一主成分有助于降维；健康构成的细分差异在敏感性分析中另行评估。")

    slide = slide_for(deck, "主成分分析", "健康综合指标的 PCA 结果")
    picture(slide, folder / "pca.png", 1.75, 1.59, 9.75)

    slide = slide_for(deck, "多变量二元逻辑回归", "结局变量与协变量设定")
    table(slide, [
        ("变量类型", "建模方式"),
        ("二元结局", "短睡眠（<7 小时）与非短睡眠（≥7 小时）"),
        ("连续协变量", "综合自评健康分数、BMI"),
        ("分类协变量", "未成年子女数、就业、年龄、记录性别、收入、教育、婚姻、运动、吸烟"),
    ], 1.79, [2.86, 8.98], row_height=.58, size=17)
    source_image(slide, "analysis.py", 148, 152, .75, 4.46, 8.58)
    textbox(slide, "分类变量通过参照组及虚拟变量编码进入模型。", 9.58, 4.64, 3.05, 1.15, 16, MUTED)

    slide = slide_for(deck, "多变量二元逻辑回归", "Logit 链接函数与条件概率")
    equation(slide, folder, r"\eta_i=\beta_0+\sum_{j=1}^{q}\beta_jx_{ij}", .74, 1.91, 25, 5.8)
    equation(slide, folder, r"\log\frac{p_i}{1-p_i}=\eta_i", .74, 3.06, 25, 5.8)
    equation(slide, folder, r"p_i=\Pr(Y_i=1\mid\mathbf{x}_i)=\frac{1}{1+e^{-\eta_i}}", .74, 4.23, 24, 6.20)
    picture(slide, folder / "logit.png", 7.00, 1.87, 5.53)
    note(slide, "回归系数作用于对数优势尺度；逆 Logit 链接将线性预测值转换为条件概率。")

    slide = slide_for(deck, "多变量二元逻辑回归", "最大似然估计")
    equation(slide, folder, r"\ell(\boldsymbol{\beta})=\sum_{i=1}^{n}\left[y_i\log p_i+(1-y_i)\log(1-p_i)\right]",
             .73, 1.84, 24)
    equation(slide, folder, r"\widehat{\boldsymbol{\beta}}=\arg\max_{\boldsymbol{\beta}}\,\ell(\boldsymbol{\beta})",
             .73, 3.02, 23)
    source_image(slide, "analysis.py", 152, 154, .75, 4.10, 9.04)
    note(slide, "基于观测结局的 Bernoulli 对数似然，通过数值迭代估计所有回归系数。")

    overall = tests["overall_logit"]
    slide = slide_for(deck, "假设检验｜七步法", "主回归模型的整体似然比检验")
    test_steps(slide, [
        ("待检验参数", "11 个因素对应的 49 个非截距回归系数。"),
        ("原假设", (r"H_0:\ \beta_1=\cdots=\beta_{49}=0", "约束模型仅含截距。")),
        ("备择假设", (r"H_1:\ \exists j,\ \beta_j\ne0", "至少一个斜率系数非零。")),
        ("检验统计量", (r"G^2=2\left(\ell_{\mathrm{full}}-\ell_{\mathrm{null}}\right)",
                        "在原假设下近似服从 χ²(49)。")),
        ("拒绝域", (rf"G^2>{overall['critical']:.2f}", "右尾检验，显著性水平 α = 0.05。")),
        ("样本计算", f"完整模型 ℓ = {overall['full_log_likelihood']:,.2f}；"
                     f"仅截距 ℓ = {overall['null_log_likelihood']:,.2f}。G² = {overall['statistic']:,.2f}，p < 0.001。"),
        ("统计结论", "拒绝原假设。主模型相较仅截距模型显著改善样本内拟合。"),
    ], folder)
    textbox(slide, "该检验评估联合显著性；变量层面的拟合贡献在后续逐项删除分析中比较。",
            7.42, 5.55, 5.1, .79, 14, MUTED)

    slide = slide_for(deck, "调整后关联", "固定协变量条件下的概率差")
    table(slide, [
        ("健康分数设定", "模型估计的短睡眠概率"),
        ("第 25 百分位（P25）", f"{health.baseline_probability:.2%}"),
        ("第 75 百分位（P75）", f"{health.comparison_probability:.2%}"),
    ], 1.94, [3.37, 2.48], row_height=.55, size=16)
    equation(slide, folder, rf"\widehat{{\Delta}}_{{\mathrm{{pp}}}}=100(\widehat{{p}}_{{75}}-\widehat{{p}}_{{25}})"
             rf"\approx{health.difference_pp:.2f}", .76, 4.14, 22, 5.85)
    source_image(slide, "analysis.py", 174, 177, 6.85, 2.62, 5.77)
    note(slide, "其余分类协变量取样本众数，连续协变量取中位数。差值单位为百分点。")

    slide = slide_for(deck, "调整后关联", "预设对比的调整后概率差")
    picture(slide, folder / "contrasts.png", .66, 1.58, 9.1)
    textbox(slide, "每项展示一个预设对比。就业对比为无法工作与受薪就业。",
            9.97, 2.23, 2.67, 1.55, 18)
    textbox(slide, "单一对比对类别选择敏感。", 9.97, 4.38, 2.66, 1.03, 18, MUTED)

    slide = slide_for(deck, "调整后关联", "类别选择对概率差排序的影响")
    child = expanded.loc[expanded.variable.eq("children")].set_index("level")
    table(slide, [("固定其他协变量的对比", "调整后短睡眠概率差"),
                  ("2 名未成年子女 vs. 0 名", f"{child.at['2', 'difference_pp']:+.2f} 个百分点"),
                  ("≥3 名未成年子女 vs. 0 名", f"{child.at['3+', 'difference_pp']:+.2f} 个百分点"),
                  ("综合健康分数 P75 vs. P25", f"{health.difference_pp:+.2f} 个百分点")],
          1.85, [7.5, 4.3], row_height=.59, size=18)
    textbox(slide, "同一模型下，未成年子女数选用不同对比水平，可得到不同的差异排序。",
            .72, 4.62, 11.8, .66, 19)
    link(slide, "类别层面的完整对比结果",
         "https://github.com/yuesiwang-del/brfss-short-sleep/blob/main/results/expanded_contrasts_preview.png",
         5.81)

    slide = slide_for(deck, "变量贡献分析", "逐项删除法与对数似然损失")
    vertical_list(slide, [
        ("完整模型", "在同一完整案例样本上拟合 11 项协变量。"),
        ("约简模型", "每次删除一个因素对应的全部系数项。"),
        ("重新极大化似然", "重估其余系数，比较重新拟合后的对数似然。"),
    ], .72, 1.71, 5.11, 1.19)
    source_image(slide, "factor_importance.py", 22, 24, 5.90, 2.38, 6.7)
    equation(slide, folder, r"\Delta\ell_j=\ell_{\mathrm{full}}-\ell_{(-j)}", .74, 5.56, 25)
    note(slide, "对数似然损失越大，该因素对当前样本拟合的条件贡献越大。")

    slide = slide_for(deck, "主分析结果", "协变量的条件拟合贡献排序")
    picture(slide, folder / "ranking.png", .64, 1.58, 9.55)
    panel(slide, 10.19, 1.78, 2.60, 3.94, "#FFF4C7", "#FFDE31")
    textbox(slide, f"{ranking.iloc[0].log_likelihood_loss:,.1f}", 10.32, 2.09, 2.35, .68, 27, BLUE, True)
    textbox(slide, "删除综合自评健康分数后的对数似然损失居首，其次为年龄组及教育程度。",
            10.32, 3.10, 2.32, 2.16, 17)

    slide = slide_for(deck, "统计推断", "调整后概率差与 95% 置信区间")
    picture(slide, folder / "intervals.png", .62, 1.61, 8.9)
    panel(slide, 9.62, 1.72, 3.13, 4.15, accent=BLUE)
    textbox(slide, "健康分数 P75 vs. P25", 9.76, 1.88, 3.0, .73, 18, BLUE, True)
    textbox(slide, f"{health_ci.difference_pp:+.2f} 个百分点", 9.76, 2.67, 3.0, .65, 19, INK, True)
    textbox(slide, f"95% CI：{health_ci.ci95_lower_pp:.2f} 至 {health_ci.ci95_upper_pp:.2f} 个百分点",
            9.76, 3.48, 3.0, 1.10, 16)
    equation(slide, folder, r"\widehat{\Delta}\ \pm\ 1.96\,\mathrm{SE}(\widehat{\Delta})",
             9.76, 4.88, 18, 2.95)
    textbox(slide, "采用 Delta 方法计算标准误；分析条件于已估计的 PCA 得分与指定的协变量取值。",
            .72, 6.68, 11.8, .34, 13, MUTED)

    slide = slide_for(deck, "模型评估", "ROC 曲线与留出样本 AUC")
    picture(slide, folder / "roc.png", .69, 1.7, 7.45)
    panel(slide, 8.26, 1.78, 4.48, 4.44, accent=BLUE)
    textbox(slide, f"AUC  {checks['roc_auc']:.3f}", 8.41, 2.01, 4.18, .71, 31, BLUE, True)
    textbox(slide, f"按结局分层划分 80% 训练集与 20% 测试集。测试集含 {checks['test_rows']:,} 条记录。",
            8.41, 3.04, 4.12, 1.26, 17)
    textbox(slide, "PCA 参数及回归系数仅在训练集估计。AUC 反映模型在留出样本中的判别能力。",
            8.41, 4.67, 4.12, 1.42, 17, MUTED)

    slide = slide_for(deck, "敏感性分析 I", "纳入当前哮喘的扩展模型")
    picture(slide, folder / "asthma.png", .65, 2.01, 6.40)
    asthma_ranks = asthma_ranking.set_index("variable")
    asthma_rank = asthma_ranking.index[asthma_ranking.variable.eq("asthma")].item() + 1
    table(slide, [("删除的协变量", "对数似然损失"),
                  ("综合健康分数（第 1）", f"{asthma_ranks.at['health_pc','log_likelihood_loss']:,.1f}"),
                  ("年龄组（第 2）", f"{asthma_ranks.at['age','log_likelihood_loss']:,.1f}"),
                  (f"当前哮喘（第 {asthma_rank}）", f"{asthma_ranks.at['asthma','log_likelihood_loss']:,.1f}")],
          2.31, [3.13, 1.99], row_height=.49, size=14, x=7.34)
    textbox(slide, f"哮喘的调整后概率差为 {asthma['adjusted_difference_pp']:+.2f} 个百分点。",
             .72, 5.42, 11.82, .47, 18)
    note(slide, f"健康分数的 P75–P25 概率差由 {asthma_comparison.difference_pp_primary:.2f} "
                f"变为 {asthma_comparison.difference_pp_with_asthma:.2f} 个百分点；整项贡献仍居首。")

    slide = slide_for(deck, "敏感性分析 II", "替代健康变量设定：三项指标分别纳入")
    split = read("separate_health_contrasts.csv").set_index("variable")
    separate_ranks = split_ranking.loc[split_ranking.variable.ne("health_block")].reset_index(drop=True)
    rank_details = separate_ranks.set_index("variable")
    table(slide, [("健康指标", "10 天 vs. 0 天的概率差", "对数似然损失", "13 项中排名"), *[
        (TITLES[key], f"{split.at[key,'difference_pp']:+.2f} 个百分点",
         f"{rank_details.at[key,'log_likelihood_loss']:,.1f}",
         f"{separate_ranks.index[separate_ranks.variable.eq(key)].item()+1}")
        for key in ("mental", "physical")
    ]], 1.97, [3.30, 3.75, 2.65, 2.10], row_height=.60, size=16)
    textbox(slide, "自评总体健康、心理健康不佳天数与身体健康不佳天数同时纳入，保留其余十项协变量。",
            .72, 4.31, 11.8, .83, 19)
    block = split_ranking.set_index("variable").loc["health_block", "log_likelihood_loss"]
    note(slide, f"联合移除三项健康指标的对数似然损失为 {block:,.1f}，高于单独移除任一其他因素。")

    slide = slide_for(deck, "讨论与结论", "主要发现、稳健性与研究局限")
    table(slide, [
        ("分析环节", "结论"),
        ("主分析", "综合自评健康分数的条件拟合贡献居首，其次为年龄组及教育程度。"),
        ("哮喘扩展模型", "纳入当前哮喘后，综合自评健康分数的贡献排名仍为第一。"),
        ("健康指标拆分", "心理不佳天数的拟合贡献高于身体不佳天数。"),
    ], 1.82, [3.20, 8.60], row_height=.72, size=17)
    panel(slide, .67, 4.96, 11.94, 1.66, accent=BLUE)
    textbox(slide, "研究局限", .72, 5.22, 11.8, .46, 17, BLUE, True)
    textbox(slide, "横断面自报数据无法确立时间顺序；估计基于未加权完整案例样本。",
            .72, 5.91, 11.8, .54, 18)

    slide = slide_for(deck, "参考资料", "数据来源与可复现分析")
    link(slide, "CDC 2022 年 BRFSS 数据与技术文档", "https://www.cdc.gov/brfss/annual_data/annual_2022.html", 2.01)
    link(slide, "CDC 成人短睡眠指标定义", "https://www.cdc.gov/cdi/indicator-definitions/sleep.html", 2.74)
    link(slide, "GitHub：分析脚本与完整结果", "https://github.com/yuesiwang-del/brfss-short-sleep", 3.47)
    textbox(slide, "课程参考：Chap M12（主成分分析）；Chap 11 §11-10（逻辑回归）。", .72, 4.49, 11.7, .92, 19, MUTED)

    slide = slide_for(deck, "参考表", "完整案例筛选明细")
    table(slide, [("筛选字段", "本步剔除", "本步剩余"), *[
        (flow_names[row.field], f"{row.excluded:,}" if row.field != "raw" else "—", f"{row.remaining:,}")
        for row in flow.itertuples()
    ]], 1.53, [5.6, 3.1, 3.1], row_height=.29, size=13)

    add_reference_tables(deck, contrasts)
    deck.save(ROOT / "short_sleep_presentation_zh.pptx")


def add_reference_tables(deck, contrasts):
    slide = slide_for(deck, "参考表", "主模型的预设对比与调整后概率差")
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
