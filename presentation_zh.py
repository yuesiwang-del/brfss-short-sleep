"""Build the Chinese course presentation from the published analysis outputs."""

import json
from functools import lru_cache
from subprocess import CalledProcessError, check_output
from urllib.request import urlopen
from pathlib import Path
from tempfile import TemporaryDirectory

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
from matplotlib.ticker import PercentFormatter
import numpy as np
import pandas as pd
from PIL import Image, ImageDraw, ImageFont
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


def flow_cards(slide, steps, y, height=1.72, connect=True):
    gap, left, total = .43, .72, 11.9
    width = (total - gap * (len(steps) - 1)) / len(steps)
    for index, (heading, body) in enumerate(steps):
        x = left + index * (width + gap)
        panel = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y),
                                       Inches(width), Inches(height))
        panel.adjustments[0] = 0.09
        panel.fill.solid()
        panel.fill.fore_color.rgb = color("#EFF5FB" if index % 2 == 0 else "#F8FAFC")
        panel.line.color.rgb = color("#CCDCEC")
        textbox(slide, heading, x + .15, y + .17, width - .30, .41, 18, BLUE, True)
        textbox(slide, body, x + .15, y + .69, width - .30, height - .75, 15)
        if connect and index < len(steps) - 1:
            arrow = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(x + width + .08),
                                           Inches(y + height / 2 - .11), Inches(.26), Inches(.22))
            filled(arrow, BLUE)


def takeaway(slide, value, y=6.19, height=.55):
    band = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(.72), Inches(y),
                                  Inches(11.9), Inches(height))
    band.adjustments[0] = .12
    filled(band, "#FFF0A5")
    textbox(slide, value, .91, y + .085, 11.49, height - .13, 17, INK, True)


@lru_cache
def github_source(filename):
    try:
        content = check_output(["git", "show", f"{SOURCE_REVISION}:{filename}"], cwd=ROOT)
    except (CalledProcessError, FileNotFoundError):
        url = f"https://raw.githubusercontent.com/yuesiwang-del/brfss-short-sleep/{SOURCE_REVISION}/{filename}"
        with urlopen(url, timeout=15) as response:
            content = response.read()
    return content.decode("utf-8").splitlines()


def source_image(slide, folder, filename, first, last, x, y, width, extra=()):
    source_lines = github_source(filename)
    numbers = [*range(first, last + 1), *extra]
    lines = [source_lines[number - 1] for number in numbers]
    range_label = f"L{first}–L{last}" + "".join(f", L{number}" for number in extra)
    mono = font_manager.findfont("DejaVu Sans Mono")
    regular = ImageFont.truetype(mono, 27)
    header_font = ImageFont.truetype(mono, 24)
    common_indent = min(len(line) - len(line.lstrip()) for line in lines if line.strip())
    canvas_width = 1360
    line_height = 36
    image = Image.new("RGB", (canvas_width, 79 + line_height * len(lines)), "#F6F8FA")
    draw = ImageDraw.Draw(image)
    draw.rectangle((0, 0, canvas_width, 51), fill="#E9F0F7")
    draw.text((22, 12), f"GitHub  /  {filename}  /  {range_label}", font=header_font, fill="#223953")
    for index, (number, line) in enumerate(zip(numbers, lines, strict=True)):
        top = 60 + index * line_height
        draw.text((21, top), f"{number:>3}", font=regular, fill="#60748a")
        source = line[common_indent:]
        size = 27
        font = regular
        while draw.textlength(source, font=font) > canvas_width - 112:
            size -= 1
            font = ImageFont.truetype(mono, size)
        draw.text((101, top), source, font=font, fill="#142b45")
    path = folder / f"source_{Path(filename).stem}_{first}_{last}.png"
    image.save(path)
    shape = picture(slide, path, x, y, width)
    shape.click_action.hyperlink.address = f"{GITHUB}/blob/{SOURCE_REVISION}/{filename}#L{first}-L{numbers[-1]}"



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
    expanded = read("expanded_contrasts_preview.csv", dtype={"level": str})
    health = contrasts.loc[contrasts.variable.eq("health_pc")].iloc[0]
    asthma = summaries["asthma_sensitivity"]
    asthma_comparison = read("asthma_sensitivity.csv").set_index("variable").loc["health_pc"]
    for key, rows in rates.groupby("variable", sort=False):
        chart_group(key, rows, folder / f"{key}.png")
    chart_sleep(folder / "sleep.png")
    chart_pca(correlation, pca, folder / "pca.png")
    chart_ranking(contrasts, "difference_pp", "模型估计的短睡眠概率差（百分点）",
                  folder / "contrasts.png", signed=True)
    chart_ranking(ranking, "log_likelihood_loss", "去掉整个因素后的对数似然下降量",
                  folder / "ranking.png")

    deck = Presentation()
    deck.slide_width, deck.slide_height = Inches(13.333), Inches(7.5)
    slide = slide_for(deck, "应用统计课程项目", "成年人短睡眠的相关因素分析")
    textbox(slide, "基于 2022 年 BRFSS 问卷数据", .73, 1.65, 11.8, .65, 24, BLUE, True)
    flow_cards(slide, [
        (f"{summaries['analysis_rows']:,} 人", "共同分析样本"),
        (f"{summaries['short_sleep_rate']:.1%}", "报告每天睡眠少于 7 小时"),
        ("11 个因素", "主成分分析与多因素逻辑回归"),
    ], 2.72, 1.78, connect=False)
    takeaway(slide, "同时考虑其他因素后，哪一项与短睡眠的关联最强？", 5.4, .72)

    slide = slide_for(deck, "研究问题与流程", "从原始问卷到整项因素排名")
    flow_cards(slide, [
        ("清洗数据", "统一缺失值编码；定义短睡眠。"),
        ("看各组比例", "先看样本中的原始组间差异。"),
        ("合成分数", "用 PCA 概括三项自评健康指标。"),
        ("拟合模型", "同时纳入 11 个因素。"),
        ("比较与补充", "给整项因素排名；再检查哮喘和拆分健康指标。"),
    ], 2.18, 2.5)
    takeaway(slide, "先看样本中的差异，再用同一个模型比较多个因素。", 5.55, .65)

    slide = slide_for(deck, "数据清洗", "每一步从上一步保留的记录中筛选")
    flow = read("sample_flow.csv")
    flow_names = {"raw": "CDC 原始记录", "sleep_hours": "睡眠时长", **TITLES}
    flow_counts = flow.set_index("field").remaining
    flow_cards(slide, [
        (f"{flow_counts.at['raw']:,} 条", "CDC 原始问卷记录"),
        (f"{flow_counts.at['sleep_hours']:,} 条", "睡眠时长有效"),
        (f"{flow_counts.at['bmi']:,} 条", "原有分析字段齐全"),
        (f"{flow_counts.at['asthma']:,} 条", "再确认哮喘状态有效；用于所有模型"),
    ], 1.9, 1.72)
    source_image(slide, folder, "analysis.py", 108, 110, .72, 4.12, 11.9)
    takeaway(slide, "同一记录只剔除一次。牙齿脱落字段不参与筛选。", 6.26, .56)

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
    flow_cards(slide, [
        ("0.27", "总体健康与心理不佳天数"),
        ("0.50", "总体健康与身体不佳天数"),
        ("0.31", "心理不佳天数与身体不佳天数"),
    ], 1.79, 1.45, connect=False)
    textbox(slide, "先标准化  z =（原值 − 均值）÷ 标准差", .72, 3.55, 11.9, .33, 17, BLUE, True)
    textbox(slide, "再计算  r = Σ（两项标准分的乘积）÷ (n − 1)", .72, 4.02, 11.9, .36, 17)
    source_image(slide, folder, "analysis.py", 114, 116, .72, 4.57, 11.9)
    takeaway(slide, "例如，心理不佳天数较多的人，平均也倾向于给总体健康打更差的分。", 6.35, .54)

    slide = slide_for(deck, "主成分分析", "怎么给每个人算综合自评健康分数")
    weights = pca["pc1_weights"]
    flow_cards(slide, [
        ("三个标准分", "总体健康、心理不佳天数、身体不佳天数"),
        ("乘上对应权重", f"{weights['general']:.3f}、{weights['mental']:.3f}、{weights['physical']:.3f}"),
        ("加总得到分数", "分数越高，综合自评健康越差"),
    ], 1.85, 1.6)
    textbox(slide, "权重来自相关矩阵中最大特征值对应的特征向量。", .72, 3.69, 11.9, .38, 17)
    source_image(slide, folder, "analysis.py", 117, 120, .72, 4.15, 10.75, extra=(136,))
    takeaway(slide, "举例：标准分为 (0, 1, 0)，综合分数 = 0 + 0.494 × 1 + 0 = 0.494。", 6.31, .57)

    slide = slide_for(deck, "主成分分析", "载荷告诉我们：哪项指标跟综合分数更贴近？")
    flow_cards(slide, [
        (f"{pca['pc1_loadings']['general']:.2f}", "总体健康与综合分数"),
        (f"{pca['pc1_loadings']['mental']:.2f}", "心理不佳天数与综合分数"),
        (f"{pca['pc1_loadings']['physical']:.2f}", "身体不佳天数与综合分数"),
    ], 1.8, 1.47, connect=False)
    textbox(slide, "以身体不佳天数为例", .72, 3.61, 11.9, .45, 18, BLUE, True)
    flow_cards(slide, [
        (f"{weights['physical']:.3f}", "计算分数时用的权重"),
        ("× √1.733", "乘以第一主成分标准差"),
        ("≈ 0.82", "得到它与综合分数的相关系数"),
    ], 4.16, 1.45)
    source_image(slide, folder, "analysis.py", 121, 122, .72, 5.86, 9.1)

    slide = slide_for(deck, "主成分分析", "57.8% 是原来三个指标保留下来的方差比例")
    share = pca["explained_variance"][0]
    flow_cards(slide, [
        ("3", "三项标准化指标的总方差，1 + 1 + 1"),
        (f"{3 * share:.3f}", "合成后的第一主成分方差"),
        (f"{share:.1%}", f"{3 * share:.3f} ÷ 3，保留了略多于一半的差异"),
    ], 1.86, 1.83)
    source_image(slide, folder, "analysis.py", 121, 122, .72, 4.16, 11.9)
    textbox(slide, f"KMO = {pca['kmo']:.3f}。Bartlett 球形检验 χ²({pca['bartlett_df']}) = "
            f"{pca['bartlett_chi2']:,.1f}，p {pca['bartlett_p']}。",
            .72, 5.81, 11.8, .68, 17, MUTED)

    slide = slide_for(deck, "主成分分析", "三项指标如何合成一个分数")
    picture(slide, folder / "pca.png", 1.75, 1.59, 9.75)

    slide = slide_for(deck, "逻辑回归", "从问卷的 0 和 1 到模型估计的概率")
    flow_cards(slide, [
        ("定义结果", "少于 7 小时记 1；至少 7 小时记 0。"),
        ("一起拟合", "综合健康分数和另外 10 个因素一起进入模型。"),
        ("比较两个条件", "固定其他因素，只改一项；算两次概率后相减。"),
    ], 1.92, 1.88)
    source_image(slide, folder, "analysis.py", 148, 152, .72, 4.2, 10.7)
    textbox(slide, "健康分数和体重指数保留连续取值；就业和年龄组按类别进入模型。",
            .72, 6.42, 11.8, .44, 16, MUTED)

    slide = slide_for(deck, "逻辑回归", "同一套系数，代入每个人自己的取值")
    flow_cards(slide, [
        ("输入各人的取值", "例如健康分数、体重指数、就业类别"),
        ("算出 η", "截距 + 每项取值 × 对应系数"),
        ("转换成概率", "p = 1 / (1 + exp(−η))"),
    ], 2.0, 1.92)
    textbox(slide, "ηᵢ = β₀ + β₁xᵢ₁ + β₂xᵢ₂ + … + βₖxᵢₖ", .72, 4.32, 11.8, .56, 25, BLUE, True)
    takeaway(slide, "不同受访者用自己的取值，但共享同一套回归系数。", 5.77, .67)

    slide = slide_for(deck, "逻辑回归", "用真实的 0 和 1 求出系数")
    flow_cards(slide, [
        ("试一组系数", "给每个人算一个短睡眠概率 p。"),
        ("对照实际回答", "短睡眠看 p；非短睡眠看 1 − p。"),
        ("让得分最高", "反复调系数；这是最大似然估计。"),
    ], 1.82, 1.66)
    textbox(slide, "对数似然 ℓ(β) = Σᵢ [yᵢ log(pᵢ) + (1 − yᵢ) log(1 − pᵢ)]",
            .72, 3.84, 11.8, .49, 20, BLUE, True)
    source_image(slide, folder, "analysis.py", 152, 154, .72, 4.54, 11.9)
    takeaway(slide, "健康分数的模型系数是 0.258。它是对数优势的变化，概率还要经过上页的转换。", 6.28, .58)

    slide = slide_for(deck, "逻辑回归", "固定其他条件，只改变健康分数")
    flow_cards(slide, [
        (f"{health.baseline_probability:.2%}", "放入第 25 百分位的健康分数"),
        (f"{health.comparison_probability:.2%}", "换成第 75 百分位的健康分数"),
        (f"{health.difference_pp:+.2f} 个百分点", "相减得到模型估计的概率差"),
    ], 1.93, 1.67)
    source_image(slide, folder, "analysis.py", 174, 177, .72, 4.03, 11.9)
    takeaway(slide, "两次计算使用同一套系数。年龄、就业等其他条件固定。", 6.27, .57)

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
    flow_cards(slide, [
        ("完整模型", "同一批 299,943 人，纳入 11 项。"),
        ("拿掉一个因素", "例如就业的所有类别一起移除。"),
        ("重新拟合并比较", "重估剩余系数；拟合降得越多，排名越靠前。"),
    ], 1.84, 1.72)
    textbox(slide, "拟合损失 = 完整模型对数似然 − 去掉该因素后的对数似然",
            .72, 3.82, 11.8, .56, 20, BLUE, True)
    source_image(slide, folder, "factor_importance.py", 22, 24, .72, 4.49, 11.9)
    takeaway(slide, "11 次比较用同一批受访者，每次只改模型中的一个完整因素。", 6.28, .56)

    slide = slide_for(deck, "主结果｜整项因素排名", "综合自评健康分数排第一")
    picture(slide, folder / "ranking.png", .64, 1.58, 9.55)
    textbox(slide, f"{ranking.iloc[0].log_likelihood_loss:,.1f}", 10.33, 2.09, 2.9, .68, 27, BLUE, True)
    textbox(slide, "拿掉综合健康分数后的拟合损失。年龄第二，教育程度第三。",
            10.33, 3.18, 2.65, 1.98, 18)

    slide = slide_for(deck, "补充分析｜哮喘", "把当前哮喘单独加进回归")
    picture(slide, folder / "asthma.png", .65, 2.0, 6.55)
    textbox(slide, f"{asthma['adjusted_difference_pp']:+.2f} 个百分点", 7.63, 2.21, 4.9, .59, 29, BLUE, True)
    textbox(slide, "固定其他因素时，有当前哮喘与无当前哮喘之间的估计差。",
            7.63, 3.04, 4.78, 1.04, 21)
    textbox(slide, f"健康分数 P75 对 P25 的概率差，从 {asthma_comparison.difference_pp_primary:.2f} 变成 "
            f"{asthma_comparison.difference_pp_with_asthma:.2f} 个百分点。", .72, 5.35, 11.8, .79, 20, MUTED)

    slide = slide_for(deck, "补充分析｜拆开健康指标", "心理和身体分别比同样的 10 天")
    split = read("separate_health_contrasts.csv").set_index("variable")
    table(slide, [("过去 30 天的比较", "0 天", "10 天", "概率差（百分点）"), *[
        (TITLES[key], f"{split.at[key,'baseline_probability']:.1%}",
         f"{split.at[key,'comparison_probability']:.1%}", f"{split.at[key,'difference_pp']:+.2f}")
        for key in ("mental", "physical")
    ]], 2.22, [4.4, 2.0, 2.0, 3.35], row_height=.54, size=18)
    textbox(slide, "在同一批人中，把综合分数换成总体健康、心理不佳天数和身体不佳天数。比较其中一项时，另外两项和其他因素保持相同。",
            .72, 4.35, 11.8, 1.0, 21)

    slide = slide_for(deck, "结论与局限", "同时考虑其他因素后，综合健康的关联最突出")
    flow_cards(slide, [
        ("整体排名第一", "拿掉综合自评健康分数后，主模型的拟合变差最多。"),
        ("+6.19 个百分点", "健康分数 P75 对 P25 的短睡眠概率估计差。"),
        ("两项补充", "加入哮喘后差值变化不大；拆分后心理不佳天数的估计差更大。"),
    ], 2.08, 2.19, connect=False)
    takeaway(slide, "健康和睡眠来自同一次自报调查，结果描述样本关联，无法判断先后。", 5.45, .72)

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
