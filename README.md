# 红白葡萄酒质量预测：跨品类迁移与可解释性分析

UCI Wine Quality 数据集的机器学习数据分析课程项目。项目按“数据层面 → 方法层面 → 分析层面 → 验证层面”组织，覆盖数据审计、回归/二分类/有序分类建模、重复样本泄漏分析、跨品类迁移、置换重要性与部分依赖分析。

- 报告 PDF：[reports/项目报告_红白葡萄酒质量预测.pdf](reports/项目报告_红白葡萄酒质量预测.pdf)
- 报告 Word：[reports/项目报告_红白葡萄酒质量预测.docx](reports/项目报告_红白葡萄酒质量预测.docx)
- 代码仓库：<https://github.com/KinsenZhang/wine-quality-analysis>

## 主要结果

数据为 6497 条样本（红 1599、白 4898），11 项理化指标，质量评分范围 3—9。

| 任务 | 模型 | 关键指标 |
|---|---|---|
| 质量评分回归 | 随机森林 | 5 折 CV RMSE 0.611±0.004；测试集 RMSE 0.612、R² 0.509、Spearman 0.718 |
| 优质酒二分类（quality ≥ 7） | 随机森林 | 测试集 ROC-AUC 0.925、PR-AUC 0.805；默认阈值 F1 0.662，OOF 阈值 0.39 下 F1 0.713 |
| 有序质量分类（3—9 共 7 类） | 随机森林 | QWK 0.637、准确率 0.675、宏平均 F1 0.384 |

数据层面的关键发现：

- 数据中有 1179 条冗余记录、993 个重复组，涉及 2172 行；仅按 11 项特征统计有 5318 个唯一特征向量。
- 普通随机划分下，平均 27.62% 的测试样本与训练集存在完全相同的特征向量；随机划分测试 RMSE 0.604，按重复组划分 0.685。
- 按酒种内去重后剩 5320 行，5 折 CV RMSE 0.685±0.014，与分组划分互相印证。
- 跨品类迁移明显退化：红→白 RMSE 0.855（R² 0.056），白→红 RMSE 1.052（R² −0.694）；域内 RMSE 分别为 0.558、0.596。

## 目录结构

```text
.
├─ data/                 # UCI 原始 CSV（已随仓库提供）
├─ src/
│  ├─ download_data.py   # 下载数据
│  ├─ run_analysis.py    # 全部实验，写入 results/ 与 figures/
│  └─ make_report.py     # 读取真实结果，生成 reports/*.docx
├─ results/              # 数据哈希、指标 JSON/CSV、每个种子的结果
├─ figures/              # 12 张分析图
├─ reports/              # Word 与 PDF 报告
├─ requirements.txt
└─ README.md
```

## 复现

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
source .venv/bin/activate

pip install -r requirements.txt
python src/download_data.py
python src/run_analysis.py
python src/make_report.py
python src/verify_report.py   # 可选：核对报告与结果文件的关键数字
```

`run_analysis.py` 约 1—2 分钟可跑完（视 CPU 而定）。PDF 已随仓库提供；修改 Word 报告后可用 Word 或 LibreOffice 重新导出。报告封面的课程名、姓名、学号、班级、日期和 GitHub 地址常量位于 `src/make_report.py` 顶部，修改后重跑脚本即可。

实验环境：Python 3.12.14、scikit-learn 1.10.0、pandas 3.0.1、NumPy 2.5.5、SciPy 1.18.1、Matplotlib 3.11.2。

## 数据来源与许可

- 来源：UCI Machine Learning Repository，Wine Quality 数据集：<https://archive.ics.uci.edu/dataset/186/wine+quality>
- 原始研究：Cortez P, Cerdeira A, Almeida F, Matos T, Reis J. *Modeling wine preferences by data mining from physicochemical properties*. Decision Support Systems, 2009, 47(4): 547–553.
- 数据集许可：CC BY 4.0。
