# 成年人短睡眠的相关因素分析

基于 CDC 2022 年行为风险因素监测系统（BRFSS）公开数据的课程项目。研究问题是：在所分析的样本中，同时考虑其他因素后，健康状况、家中未成年儿童人数、就业等因素与短睡眠的关联有多大？

## 运行

需要 Python 3.11 或更新版本。首次运行会从 CDC 下载约 81 MB 的 ZIP 数据，读取时需要约 1.2 GB 临时空间。也可用 `python analysis.py --archive /path/to/LLCP2022XPT.zip` 读取已有文件。

```sh
python -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python analysis.py
python presentation.py
```

`short_sleep_presentation.pptx` 是可编辑的英文课堂展示。原始数据由脚本下载，仓库包含生成的汇总表、图和演示文件。

## 数据与分析

短睡眠定义为每 24 小时自报睡眠少于 7 小时。保留有效的 1–24 小时，将至少 7 小时编码为 0。按原始问卷与计算变量手册处理拒答、不知道和缺失；健康不佳天数及未成年儿童人数中的 88 表示零。儿童人数编码为 0、1、2、3+。年龄和吸烟使用 CDC 的计算分类，BMI 还原为 kg/m²，所有分类变量在模型中按类别处理。

| 变量 | CDC 字段 |
|---|---|
| 睡眠时长（用于构造二元结局） | SLEPTIM1 |
| 自评总体健康、心理健康不佳天数、身体健康不佳天数 | GENHLTH、MENTHLTH、PHYSHLTH |
| 家中未成年儿童人数、就业 | CHILDREN、EMPLOY1 |
| 年龄组、记录性别、家庭收入、教育、婚姻状况 | _AGEG5YR、SEXVAR、INCOME3、EDUCA、MARITAL |
| 过去一个月是否运动、吸烟、BMI | EXERANY2、_SMOKER3、_BMI5 |

1. 在全部所需字段均有效的记录中计算描述统计。445,132 条原始记录中，有 439,679 条睡眠回答有效，最终分析 301,895 条完整记录。99,719 人报告短睡眠（33.0%）。
2. 对三个健康字段做相关矩阵 PCA。将方向统一为较高代表较差健康，标准化为均值零、样本标准差一。Bartlett 球形检验的原假设是三项指标的相关矩阵为单位矩阵。KMO 为 0.611，Bartlett χ²(3) = 123,570.2，p < 0.001。项目采用探索性规则：KMO ≥ 0.50、Bartlett p < 0.05、PC1 至少解释 50% 变异且三项载荷均至少为 0.50。PC1 实际解释 57.8%，三个载荷约为 0.80、0.65、0.82（总体、心理、身体），因此用 PC1 作为较差健康分数。Bartlett 结果按课程中的普通公式报告。
3. 对是否短睡眠拟合包含 11 个因素的普通逻辑回归。比较每个因素的两种取值时，其他变量固定为相同的样本参照组合（分类取众数，连续取中位数）。完整口径和估计概率见 [比较表](results/adjusted_contrasts.csv)，固定组合见 [模型摘要](results/summary.json)。PCA 处理三个健康字段，其余解释变量直接进入回归。

## 样本结果

在选定的比较中，健康分数第 75 百分位相对第 25 百分位的估计短睡眠概率为 27.8% 相对 21.5%，差 **+6.3 个百分点**。这组估计差值的绝对值最大，其次是 35–39 岁相对 65–69 岁（+5.7 个百分点），以及当前每天吸烟相对从不吸烟（+5.1 个百分点）。两名相对零名未成年儿童的估计差值为 +4.1 个百分点。

这些数值依赖于比较取值和固定的参照组合。结果来自未加权的完整案例样本，受缺失、自报误差和横截面调查限制，结论表述为样本关联。概率用于解释已拟合模型中的关联。

## 来源

- [CDC 2022 BRFSS 年度数据及文档](https://www.cdc.gov/brfss/annual_data/annual_2022.html)
- [CDC 2022 问卷](https://www.cdc.gov/brfss/questionnaires/pdf-ques/2022-brfss-questionnaire-508.pdf)
- [CDC 2022 计算字段手册](https://www.cdc.gov/brfss/annual_data/2022/pdf/2022-calculated-variables-version4-508.pdf)
- [CDC 成人短睡眠指标定义](https://www.cdc.gov/cdi/indicator-definitions/sleep.html)
- 课程材料 Chap M12（PCA）与 Chap 11 §11-10（逻辑回归）
