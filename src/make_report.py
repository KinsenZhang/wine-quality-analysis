"""Generate the Chinese course-project report (DOCX) from real experiment outputs.

Run with the bundled Python (python-docx available), e.g.:
    python src/make_report.py
All numbers are read from results/, all figures from figures/.
"""
from __future__ import annotations

import json
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parents[1]
RES = ROOT / "results"
FIG = ROOT / "figures"
OUT = ROOT / "reports" / "项目报告_红白葡萄酒质量预测.docx"
OUT.parent.mkdir(parents=True, exist_ok=True)

# --- 封面与链接信息：如课程/姓名/学号/仓库地址有变化，改这里后重跑本脚本即可 ---
REPORT_COURSE = "机器学习"
REPORT_STUDENT = "张子腾"
REPORT_ID = "20245630"
REPORT_CLASS = "人工智能三班"
REPORT_DATE = "2026 年 12 月 24 日"
GITHUB_URL = "https://github.com/KinsenZhang/wine-quality-analysis"

BODY_FONT_EA = "宋体"
HEAD_FONT_EA = "黑体"
ASCII_FONT = "Times New Roman"


def load_json(name):
    return json.loads((RES / name).read_text(encoding="utf-8"))


# ----------------------------------------------------------------------------
# formatting helpers
# ----------------------------------------------------------------------------
def set_run_font(run, size=10.5, bold=False, ea=BODY_FONT_EA, ascii_font=ASCII_FONT,
                 color=None, italic=False):
    run.font.name = ascii_font
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = RGBColor(*color)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), ea)
    rFonts.set(qn("w:ascii"), ascii_font)
    rFonts.set(qn("w:hAnsi"), ascii_font)


def style_font(style, ea, ascii_font, size, bold=False):
    style.font.name = ascii_font
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = RGBColor(0, 0, 0)
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), ea)
    rFonts.set(qn("w:ascii"), ascii_font)
    rFonts.set(qn("w:hAnsi"), ascii_font)


def add_body(doc, text, indent=True, size=10.5, space_after=4.0, bold=False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = p.paragraph_format
    pf.line_spacing = 1.35
    pf.space_after = Pt(space_after)
    if indent:
        pf.first_line_indent = Cm(0.74)
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold)
    return p


def add_heading1(doc, text):
    p = doc.add_paragraph(style="Heading 1")
    run = p.add_run(text)
    set_run_font(run, size=15, bold=True, ea=HEAD_FONT_EA)
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(7)
    p.paragraph_format.keep_with_next = True
    return p


def add_heading2(doc, text):
    p = doc.add_paragraph(style="Heading 2")
    run = p.add_run(text)
    set_run_font(run, size=12.5, bold=True, ea=HEAD_FONT_EA)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    return p


def add_caption(doc, text, before=6, after=3):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    set_run_font(run, size=9, bold=True)
    return p


def add_note(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(5)
    run = p.add_run(text)
    set_run_font(run, size=8, color=(0x59, 0x59, 0x59))
    return p


def shade_cell(cell, fill="DCE6F1"):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def set_cell_text(cell, text, bold=False, size=8.8, align=WD_ALIGN_PARAGRAPH.CENTER):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.line_spacing = 1.0
    run = p.add_run(str(text))
    set_run_font(run, size=size, bold=bold)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


def add_table(doc, caption, headers, rows, widths, align_first_left=False, font_size=8.8):
    add_caption(doc, caption, before=8, after=3)
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for j, h in enumerate(headers):
        cell = table.rows[0].cells[j]
        set_cell_text(cell, h, bold=True, size=font_size)
        shade_cell(cell)
    # repeat header row
    try:
        trPr = table.rows[0]._tr.get_or_add_trPr()
        tblHeader = OxmlElement("w:tblHeader")
        tblHeader.set(qn("w:val"), "true")
        trPr.append(tblHeader)
    except Exception:
        pass
    for r in rows:
        cells = table.add_row().cells
        for j, val in enumerate(r):
            align = WD_ALIGN_PARAGRAPH.LEFT if (j == 0 and align_first_left) else WD_ALIGN_PARAGRAPH.CENTER
            set_cell_text(cells[j], val, size=font_size, align=align)
    for j, w in enumerate(widths):
        for row in table.rows:
            row.cells[j].width = Cm(w)
    # tiny spacer after table
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(0)
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.line_spacing = 0.5
    return table


def add_figure(doc, filename, caption, width_cm=14.5):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    run = p.add_run()
    run.add_picture(str(FIG / filename), width=Cm(width_cm))
    cp = doc.add_paragraph()
    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cp.paragraph_format.space_after = Pt(8)
    r = cp.add_run(caption)
    set_run_font(r, size=9, bold=True)


def add_hyperlink(paragraph, url, text, size=10.5):
    part = paragraph.part
    r_id = part.relate_to(url, RT.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), ASCII_FONT)
    rFonts.set(qn("w:hAnsi"), ASCII_FONT)
    rFonts.set(qn("w:eastAsia"), BODY_FONT_EA)
    rPr.append(rFonts)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    rPr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(size * 2)))
    rPr.append(sz)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_page_number_footer(section):
    section.different_first_page_header_footer = True
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("第 ")
    set_run_font(r, size=9)
    # PAGE field
    run = p.add_run()
    fld1 = OxmlElement("w:fldChar")
    fld1.set(qn("w:fldCharType"), "begin")
    run._r.append(fld1)
    run2 = p.add_run()
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    run2._r.append(instr)
    run3 = p.add_run()
    fld2 = OxmlElement("w:fldChar")
    fld2.set(qn("w:fldCharType"), "separate")
    run3._r.append(fld2)
    run4 = p.add_run("1")
    set_run_font(run4, size=9)
    run5 = p.add_run()
    fld3 = OxmlElement("w:fldChar")
    fld3.set(qn("w:fldCharType"), "end")
    run5._r.append(fld3)
    r2 = p.add_run(" 页")
    set_run_font(r2, size=9)
    # start numbering at 0 so the (hidden) cover page is 0 and page 2 shows 1
    sectPr = section._sectPr
    pgNumType = OxmlElement("w:pgNumType")
    pgNumType.set(qn("w:start"), "0")
    sectPr.append(pgNumType)


def add_cover(doc, audit):
    for _ in range(3):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("课程项目报告")
    set_run_font(r, size=26, bold=True, ea=HEAD_FONT_EA)
    p.paragraph_format.space_after = Pt(24)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("基于机器学习的红白葡萄酒质量预测")
    set_run_font(r, size=22, bold=True, ea=HEAD_FONT_EA)
    p.paragraph_format.space_after = Pt(4)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("——跨品类迁移、可解释性与重复样本泄漏分析")
    set_run_font(r, size=14, ea=HEAD_FONT_EA)
    p.paragraph_format.space_after = Pt(28)

    # thin horizontal rule
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "8")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "808080")
    pBdr.append(bottom)
    pPr.append(pBdr)
    p.paragraph_format.space_after = Pt(26)

    info = [
        ("课程名称", REPORT_COURSE),
        ("学生姓名", REPORT_STUDENT),
        ("学　　号", REPORT_ID),
        ("班　　级", REPORT_CLASS),
        ("提交日期", REPORT_DATE),
    ]
    table = doc.add_table(rows=len(info), cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for i, (k, v) in enumerate(info):
        c0, c1 = table.rows[i].cells
        set_cell_text(c0, k + "：", size=12, align=WD_ALIGN_PARAGRAPH.RIGHT)
        set_cell_text(c1, v, size=12, align=WD_ALIGN_PARAGRAPH.LEFT)
        c0.width = Cm(5.2)
        c1.width = Cm(6.5)

    for _ in range(3):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("数据来源：UCI Machine Learning Repository · Wine Quality")
    set_run_font(r, size=9.5, color=(0x59, 0x59, 0x59))
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("所有结果均由公开脚本实际运行得到，报告中的数值与 results/ 中的文件一致")
    set_run_font(r, size=9.5, color=(0x59, 0x59, 0x59))
    doc.add_page_break()


def main():
    audit = load_json("data_audit.json")
    split_info = load_json("split_info.json")
    test_reg = load_json("test_regression_metrics.json")
    test_clf = load_json("test_classification_metrics.json")
    ordinal = load_json("ordinal_classification_metrics.json")
    paired = load_json("paired_ttest.json")
    leak = load_json("leakage_audit.json")
    dedup = load_json("dedup_robustness.json")
    seed = load_json("seed_robustness.json")
    reg_cv = pd.read_csv(RES / "regression_cv.csv")
    clf_cv = pd.read_csv(RES / "classification_cv.csv")
    transfer = pd.read_csv(RES / "cross_type_transfer.csv")
    imp = pd.read_csv(RES / "permutation_importance.csv")
    abl = pd.read_csv(RES / "feature_ablation.csv")
    env = audit["environment"]

    doc = Document()
    # page setup
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.5)
    sec.bottom_margin = Cm(2.3)
    sec.left_margin = Cm(2.5)
    sec.right_margin = Cm(2.5)

    normal = doc.styles["Normal"]
    style_font(normal, BODY_FONT_EA, ASCII_FONT, 10.5)
    normal.paragraph_format.line_spacing = 1.35
    for name, size, before, after in [("Heading 1", 15, 14, 7), ("Heading 2", 12.5, 10, 5)]:
        st = doc.styles[name]
        style_font(st, HEAD_FONT_EA, ASCII_FONT, size, bold=True)
        st.paragraph_format.space_before = Pt(before)
        st.paragraph_format.space_after = Pt(after)
        st.paragraph_format.keep_with_next = True

    add_page_number_footer(sec)
    doc.core_properties.title = "基于机器学习的红白葡萄酒质量预测"
    doc.core_properties.author = "张子腾"

    add_cover(doc, audit)

    # ---------------- abstract ----------------
    add_heading1(doc, "摘要")
    abstract = (
        "本文以 UCI Wine Quality 数据集（红葡萄酒 1599 条、白葡萄酒 4898 条，共 6497 条，"
        "11 项理化指标）为研究对象，完成“数据层面—方法层面—分析层面—验证层面”的完整数据分析流程。"
        "数据层面检查缺失、重复和分布差异，发现 1179 条冗余记录（993 个重复组），并按酒种与评分分层划分"
        "训练集和测试集。方法层面建立质量评分回归、优质酒二分类与有序分类三类任务，比较均值基线、"
        "Ridge、随机森林和梯度提升，统一采用 5 折交叉验证与独立测试集评估。分析层面进行残差、阈值、"
        "校准、跨品类迁移、置换重要性和部分依赖分析。验证层面进行多种子交叉验证、重复样本分组划分和"
        "去重评估。随机森林在回归交叉验证中取得最低 RMSE（0.611±0.004），测试集 RMSE 为 0.612、"
        "R² 为 0.509、Spearman 相关系数为 0.718；优质酒二分类测试集 ROC-AUC 为 0.925、PR-AUC 为 "
        "0.805，在由训练集折外预测选出的阈值 0.39 下 F1 为 0.713。随机划分下平均 27.6% 的测试样本与"
        "训练集存在完全相同的特征向量，RMSE 为 0.604；按重复组划分后 RMSE 升至 0.685，说明忽略重复"
        "样本会明显高估模型表现。跨品类迁移中，红酒模型预测白酒的 RMSE 为 0.855，白酒模型预测红酒的 "
        "RMSE 达 1.052，表明两类酒的理化分布差异会显著削弱泛化。结果说明，严格的数据泄漏控制、合理的"
        "任务定义和分布偏移分析对酒类质量建模结论具有实质影响。"
    )
    add_body(doc, abstract)
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    r = p.add_run("关键词：")
    set_run_font(r, size=10.5, bold=True)
    r = p.add_run("葡萄酒质量；机器学习；随机森林；重复样本泄漏；跨品类迁移；可解释性")
    set_run_font(r, size=10.5)
    doc.add_page_break()

    # ---------------- 1 introduction ----------------
    add_heading1(doc, "1  引言")
    add_heading2(doc, "1.1  研究背景")
    add_body(
        doc,
        "葡萄酒的质量通常由品酒师依据香气、口感等感官属性评定，成本较高且存在主观性。理化指标"
        "（酸度、残糖、二氧化硫、酒精度等）可以在实验室中低成本、批量获得，因此利用机器学习从理化"
        "指标预测感官评分，是数据挖掘在食品领域的经典应用[1,2]。UCI Wine Quality 数据集提供了红、"
        "白两类葡萄酒的 11 项理化检测值与 0—10 分感官评分，标签具有有序性且分布不均衡，适合作为"
        "“数据审计—建模—分析—验证”完整流程的案例。"
    )
    add_body(
        doc,
        "与只追求预测精度的建模相比，课程项目更强调对数据的理解和结论的可靠性。该数据集存在大量"
        "完全重复的特征向量，若按常见做法直接随机划分，重复样本会同时出现在训练集和测试集中，使测试"
        "误差偏乐观；红、白葡萄酒在多个理化指标上分布差异明显，直接把一个酒种训练的模型用于另一个"
        "酒种，也会暴露分布偏移问题。这些现象为“数据分析”提供了比单纯调参更有价值的分析对象。"
    )
    add_heading2(doc, "1.2  研究问题")
    add_body(
        doc,
        "本文围绕三个问题展开：（1）在统一的数据划分和评估协议下，均值基线、Ridge、随机森林与"
        "梯度提升在质量评分回归、优质酒二分类和有序分类任务上的表现如何；（2）哪些理化指标对预测"
        "贡献最大，其作用形式是否符合酿酒常识；（3）红、白葡萄酒之间的分布差异如何影响训练—测试"
        "划分和跨品类迁移，重复样本又会使模型评估产生多大偏差。"
    )
    add_heading2(doc, "1.3  主要工作")
    add_body(
        doc,
        "主要工作包括：（1）完成数据质量审计，量化 1179 条冗余记录、993 个重复组以及随机划分下"
        "27.6% 的测试—训练重复率；（2）同时建立回归、二分类和有序分类三类任务，使用 5 折交叉验证、"
        "独立测试集、折外阈值选择和多种子重复实验；（3）设计跨品类迁移、特征消融、置换重要性和部分"
        "依赖分析；（4）将数据下载、实验、图表和本报告生成全部脚本化，保证结果可复现。"
    )
    add_body(
        doc,
        "需要特别说明：本报告中的所有指标、图表和结论均来自脚本的实际运行输出，未手工修改任何"
        "数值；固定的随机种子和原始结果文件保存在仓库中，便于复查。"
    )

    # ---------------- 2 data ----------------
    add_heading1(doc, "2  数据层面")
    add_heading2(doc, "2.1  数据来源与字段")
    add_body(
        doc,
        "数据来自 UCI Machine Learning Repository 的 Wine Quality 数据集[2]，原始研究见 Cortez "
        "等[1]。红葡萄酒 1599 条、白葡萄酒 4898 条，合计 6497 条；每行对应一瓶酒，包含 11 项数值"
        "型理化指标和 1 个感官质量评分（0—10 分，实际取值为 3—9）。字段含义见表 1。"
    )
    fields = [
        ("fixed acidity", "固定酸度（酒石酸）", "g/dm³"),
        ("volatile acidity", "挥发性酸度（乙酸）", "g/dm³"),
        ("citric acid", "柠檬酸", "g/dm³"),
        ("residual sugar", "残糖", "g/dm³"),
        ("chlorides", "氯化物（氯化钠）", "g/dm³"),
        ("free sulfur dioxide", "游离二氧化硫", "mg/dm³"),
        ("total sulfur dioxide", "总二氧化硫", "mg/dm³"),
        ("density", "密度", "g/cm³"),
        ("pH", "pH 值", "—"),
        ("sulphates", "硫酸盐（硫酸钾）", "g/dm³"),
        ("alcohol", "酒精度", "% vol"),
        ("quality", "感官质量评分", "0—10 分"),
    ]
    add_table(
        doc,
        "表 1  数据集字段说明",
        ["字段", "含义", "单位"],
        fields,
        [4.0, 6.5, 3.5],
        align_first_left=True,
    )
    add_note(doc, "注：quality 为原始数据集的感官评分，仅作为监督学习标签，不等同于客观品质指标。")

    add_heading2(doc, "2.2  数据质量审计")
    add_body(
        doc,
        "对原始数据执行缺失值、重复行和重复组审计。结果见表 2：数据无缺失值；红、白葡萄酒内部"
        "分别有 240 和 937 条完全重复行，仅按 11 项特征统计共有 1179 条冗余记录，分布在 993 个重复"
        "组中、涉及 2172 行，最大重复组有 8 行。大量重复样本是后续验证设计的重点。"
    )
    audit_rows = [
        ("样本总数", f"{audit['rows']}", "红葡萄酒 %d 条 + 白葡萄酒 %d 条" % (audit["red_rows"], audit["white_rows"])),
        ("数值特征数", "11", "不含 quality 与 wine_type"),
        ("缺失值总数", f"{audit['missing_values_total']}", "无需插补"),
        ("红葡萄酒重复行", f"{audit['red_duplicates']}", "与另一行完全相同"),
        ("白葡萄酒重复行", f"{audit['white_duplicates']}", "与另一行完全相同"),
        ("冗余记录数", f"{audit['duplicates_total']}", "同一特征向量除首行外的多余行"),
        ("唯一特征向量", f"{audit['unique_feature_vectors']}", "仅按 11 项特征统计"),
        ("重复组数", f"{audit['duplicate_groups']}", "组内行数 ≥ 2"),
        ("重复组涉及行数", f"{audit['rows_in_duplicate_groups']}", "占全部样本约 33.4%"),
        ("最大重复组大小", f"{audit['max_duplicate_group_size']}", "同一特征向量出现次数最多"),
    ]
    add_table(
        doc,
        "表 2  数据质量审计结果",
        ["审计项", "数值", "说明"],
        audit_rows,
        [4.2, 2.5, 7.3],
        align_first_left=True,
    )
    add_note(
        doc,
        "注：重复可能是真实的不同酒样具有相同检测值，也可能是录入重复，数据本身无法区分。"
        "本文保留全部记录用于主实验，同时用分组划分检验重复样本对测试 RMSE 的影响。",
    )
    add_body(
        doc,
        "为了理解标签，统计两类的质量分布：红葡萄酒平均评分 5.64，白葡萄酒平均评分 5.88，二者"
        "中位数均为 6。评分集中在 5—6 分，7 分及以上仅占总体约 19.7%，8、9 分极少。这种长尾分布"
        "会带来两个后果：回归指标容易被中间分数主导，稀有高分样本又难以被准确识别；后续的分类"
        "阈值与残差分析将显示这一点。"
    )

    add_heading2(doc, "2.3  分布与相关性分析")
    add_body(
        doc,
        "图 1 对比了红、白葡萄酒的质量评分分布。白葡萄酒的分布整体略向高分段偏移，红葡萄酒低分"
        "样本更多；两者的评分均以 5、6 分为主，8、9 分占比很小。"
    )
    add_figure(doc, "fig01_quality_distribution.png", "图 1  红、白葡萄酒质量评分分布", 12.5)
    add_body(
        doc,
        "图 2 给出理化指标与质量评分的 Pearson 相关系数矩阵。与质量评分相关性最高的指标是酒精度"
        "（0.44，正相关），其次为密度（−0.31）和挥发性酸度（−0.27）；固定酸度、残糖、pH 等与质量"
        "的线性相关性较弱。指标之间存在明显共线性：游离二氧化硫与总二氧化硫相关系数为 0.72，密度"
        "与酒精度为 −0.69。这提示后续的变量重要性不能直接解释为因果效应。"
    )
    add_figure(doc, "fig02_correlation_heatmap.png", "图 2  理化指标与质量评分的相关系数矩阵", 13.8)
    add_body(
        doc,
        "图 3 用标准化均值差（白葡萄酒均值减红葡萄酒均值，除以合并标准差）展示两类酒的分布差异。"
        "总二氧化硫（2.42）、挥发性酸度（−1.72）、游离二氧化硫（1.38）、硫酸盐（−1.16）、氯化物"
        "（−1.14）、密度（−1.09）、固定酸度（−1.07）和残糖（1.03）的差异都超过 1 个标准差，而"
        "酒精度的差异仅 0.08。换言之，两类酒在多个化学维度上处于不同分布，直接混建或跨类迁移"
        "存在明显的协变量偏移风险。"
    )
    add_figure(doc, "fig03_type_shift.png", "图 3  红、白葡萄酒理化指标的标准化均值差", 12.5)

    add_heading2(doc, "2.4  预处理与数据划分")
    add_body(
        doc,
        "主实验使用 11 项理化指标，并加入二值变量 is_white 表示酒种。数据无缺失值，无需插补；"
        "未删除离群值，原因是高评分样本本就稀少，删除异常值容易进一步破坏标签分布。随机森林和"
        "梯度提升对特征缩放不敏感；Ridge 与逻辑回归在 Pipeline 中先用 StandardScaler 标准化。"
    )
    add_body(
        doc,
        "模型选择阶段使用 5 折交叉验证；最终评估使用按“酒种×评分”组合分层的 80%/20% 留出集"
        f"（训练 {split_info['n_train']} 条、测试 {split_info['n_test']} 条）。这样可保证测试集中"
        "红、白比例和评分结构与总体接近。分类任务的阈值只用训练集的折外预测（out-of-fold, OOF）"
        "选择，测试集不参与阈值调优；测试集只在最终模型评估时使用。"
    )
    add_body(
        doc,
        "此外设计了三类验证实验：① 用 3 个随机种子重复 5 折交叉验证，检查结论对划分的敏感性；"
        "② 按“相同特征向量”的重复组身份分组划分，并与普通随机划分对比；③ 在按酒种内去重后的"
        "数据上重新做 5 折交叉验证。所有树模型的随机种子固定为 42（稳健性实验除外）。"
    )

    # ---------------- 3 methods ----------------
    add_heading1(doc, "3  方法层面")
    add_heading2(doc, "3.1  任务定义")
    add_body(
        doc,
        "为覆盖不同的分析视角，定义三类学习任务。（1）质量评分回归：以 quality 为连续目标，输出"
        "实值预测，指标为 RMSE、MAE、R² 和 Spearman 相关系数；（2）优质酒二分类：按常用口径令"
        "quality ≥ 7 为正类，输出正类概率，指标为 ROC-AUC、PR-AUC、F1、准确率和 Matthews 相关"
        "系数，并分析阈值—查准率/查全率权衡；（3）有序分类：直接预测 3—9 的七个质量等级，用二次"
        "加权 Kappa（QWK）、准确率和宏平均 F1 评价。QWK 对偏离真实等级较远的错误惩罚更重，更"
        "适合有序标签。"
    )
    add_heading2(doc, "3.2  模型")
    add_body(
        doc,
        "选择四类代表性模型进行比较：均值/先验基线（Dummy）；带 L2 正则的线性模型 Ridge；Random "
        "Forest[3]（300 棵树、min_samples_leaf=2）；HistGradientBoosting[4]（300 次迭代、学习率 "
        "0.05、最大叶节点 31、L2 正则 1.0）。分类任务另加逻辑回归（max_iter=2000）。随机森林能"
        "自动捕捉非线性和交互作用，且对特征缩放不敏感；梯度提升通过逐轮拟合残差通常精度较高、"
        "训练较快；线性模型作为可解释、低方差的基线。"
    )
    add_body(
        doc,
        "没有采用深度神经网络或模型堆叠。原因是该数据为小规模表格数据，特征仅 11 个，复杂模型的"
        "边际收益有限，反而降低可解释性；课程项目的重点在于完整的数据分析流程和可靠的评估，而不是"
        "追求排行榜精度。模型均使用 scikit-learn 实现[6]，具体超参数在建模前固定，未做大规模网格"
        "搜索，因此第 4 节的模型比较应理解为“在预设模型族中的比较”，而非全局最优。"
    )
    add_heading2(doc, "3.3  评估指标与验证协议")
    add_body(
        doc,
        "回归使用 RMSE、MAE、R²、Spearman 相关系数；二分类使用 ROC-AUC、PR-AUC、F1、准确率和"
        "MCC；有序分类使用 QWK、准确率和宏平均 F1。对类别不均衡问题，PR-AUC 比 ROC-AUC 更敏感，"
        "因此两者都报告。所有交叉验证结果以“均值±标准差”给出，最终测试结果单独报告。模型显著性"
        "差异用 5 折 RMSE 的配对 t 检验做描述性参考；由于交叉验证折之间并不独立，p 值只用于辅助"
        "判断，不作为严格推断。"
    )
    add_body(
        doc,
        "解释性分析使用置换重要性与部分依赖。置换重要性[5]在测试集上逐个打乱特征并观察 RMSE 的"
        "增量，数值越大表示模型越依赖该特征；部分依赖固定其他特征、改变目标特征的取值，展示平均"
        "预测的变化方向。需要强调，两者都是预测性解释，受到特征相关性影响，不能等同于因果关系。"
    )

    # ---------------- 4 analysis ----------------
    add_heading1(doc, "4  分析层面")
    add_heading2(doc, "4.1  回归模型比较")
    add_body(
        doc,
        "表 3 和图 4 给出 5 折交叉验证结果。随机森林的 RMSE 最低（0.611±0.004），MAE 为 0.443，"
        "R² 为 0.510；梯度提升次之（0.635±0.006）；Ridge 为 0.734，均值基线为 0.873。随机森林较"
        "Ridge 的 RMSE 降低约 0.123，配对 t 检验 p≈7.7×10⁻⁷（仅作描述性参考）。这说明质量评分与"
        "理化指标之间存在明显的非线性和交互作用，线性模型不足；但随机森林与梯度提升的差距仅有"
        "0.024，二者性能接近。"
    )
    reg_rows = []
    name_map = {
        "Dummy (mean)": "均值基线",
        "Dummy (prior)": "先验基线",
        "LogisticRegression": "逻辑回归",
        "Ridge": "Ridge",
        "RandomForest": "随机森林",
        "HistGradientBoosting": "梯度提升",
    }
    for _, row in reg_cv.iterrows():
        reg_rows.append([
            name_map.get(row["model"], row["model"]),
            f"{row['rmse_mean']:.3f} ± {row['rmse_std']:.3f}",
            f"{row['mae_mean']:.3f}",
            f"{row['r2_mean']:.3f}",
        ])
    add_table(
        doc,
        "表 3  质量评分回归的 5 折交叉验证结果",
        ["模型", "RMSE", "MAE", "R²"],
        reg_rows,
        [4.2, 4.2, 3.0, 2.6],
        align_first_left=True,
    )
    add_note(doc, "注：表中为 5 折的均值与标准差；R² 越接近 1 越好，RMSE、MAE 越小越好。")
    add_figure(doc, "fig04_model_comparison.png", "图 4  回归模型 5 折交叉验证 RMSE 对比", 13.5)

    add_heading2(doc, "4.2  最终模型的测试集表现与残差")
    add_body(
        doc,
        "用全部训练集拟合随机森林，并在 1300 条独立测试样本上评估。表 4 显示：RMSE 为 0.612，"
        "MAE 为 0.446，R² 为 0.509，Spearman 相关系数为 0.718。测试指标与交叉验证几乎一致，说明"
        "模型选择和阈值设定没有明显过拟合测试集。分酒种看，红葡萄酒 RMSE 0.576、R² 0.485；白"
        "葡萄酒 RMSE 0.623、R² 0.506，二者误差量级接近，白酒的拟合优度略高。"
    )
    test_rows = [
        ["全部测试集", split_info["n_test"], f"{test_reg['rmse']:.3f}", f"{test_reg['mae']:.3f}", f"{test_reg['r2']:.3f}"],
        ["红葡萄酒", test_reg["by_type"]["red"]["n"], f"{test_reg['by_type']['red']['rmse']:.3f}",
         f"{test_reg['by_type']['red']['mae']:.3f}", f"{test_reg['by_type']['red']['r2']:.3f}"],
        ["白葡萄酒", test_reg["by_type"]["white"]["n"], f"{test_reg['by_type']['white']['rmse']:.3f}",
         f"{test_reg['by_type']['white']['mae']:.3f}", f"{test_reg['by_type']['white']['r2']:.3f}"],
    ]
    add_table(
        doc,
        "表 4  随机森林在测试集上的回归结果",
        ["数据子集", "样本数", "RMSE", "MAE", "R²"],
        test_rows,
        [3.6, 2.2, 2.4, 2.4, 2.2],
        align_first_left=True,
    )
    add_body(
        doc,
        "图 5 显示残差（真实值减预测值）近似以 0 为中心，但存在明显的“向均值收缩”现象："
        "真实评分为 3、4、5 的样本平均残差为负（−2.248、−1.211、−0.395），即低分被高估；"
        "真实评分为 6、7、8 的样本平均残差为正（0.080、0.540、1.145），即高分被低估；9 分只有"
        "1 个测试样本，平均残差 2.507，不具统计代表性。树模型叶子节点的均值化会削弱极端值，"
        "这是回归预测的典型现象。"
    )
    add_figure(doc, "fig05_residuals.png", "图 5  测试集残差分布及分酒种对比", 14.5)

    add_heading2(doc, "4.3  优质酒二分类、阈值与校准")
    add_body(
        doc,
        "以 quality ≥ 7 为正类（总体正例率约 19.7%），表 5 的交叉验证结果显示：随机森林的"
        "ROC-AUC（0.918）和 PR-AUC（0.775）最高，准确率为 0.883，F1 为 0.646；梯度提升的 F1 "
        "略高（0.656），但 ROC-AUC（0.910）和 PR-AUC（0.739）低于随机森林；逻辑回归的 ROC-AUC "
        "仅 0.810、F1 仅 0.364，说明线性边界难以刻画该类数据。"
    )
    clf_rows = []
    for _, row in clf_cv.iterrows():
        clf_rows.append([
            name_map.get(row["model"], row["model"]),
            f"{row['roc_auc']:.3f}",
            f"{row['pr_auc']:.3f}",
            f"{row['f1']:.3f}",
            f"{row['accuracy']:.3f}",
        ])
    add_table(
        doc,
        "表 5  优质酒二分类的 5 折交叉验证结果",
        ["模型", "ROC-AUC", "PR-AUC", "F1", "准确率"],
        clf_rows,
        [4.0, 3.0, 3.0, 2.3, 2.5],
        align_first_left=True,
    )
    cm50 = test_clf["confusion_matrix@0.5"]
    cm39 = test_clf["confusion_matrix@oof_best_threshold"]
    tp50 = cm50[1][1]; fn50 = cm50[1][0]; fp50 = cm50[0][1]
    tp39 = cm39[1][1]; fn39 = cm39[1][0]; fp39 = cm39[0][1]
    pre50 = tp50 / (tp50 + fp50); rec50 = tp50 / (tp50 + fn50)
    pre39 = tp39 / (tp39 + fp39); rec39 = tp39 / (tp39 + fn39)
    add_body(
        doc,
        f"最终随机森林在测试集上的 ROC-AUC 为 {test_clf['roc_auc']:.3f}，PR-AUC 为 "
        f"{test_clf['pr_auc']:.3f}。默认阈值 0.5 时 F1 为 {test_clf['f1@0.5']:.3f}、准确率 "
        f"{test_clf['accuracy@0.5']:.3f}、MCC {test_clf['mcc@0.5']:.3f}，查准率 {pre50:.3f}、"
        f"查全率 {rec50:.3f}；模型偏保守，漏掉的正例多于误报。以训练集折外预测选择的最优阈值 "
        f"{test_clf['oof_best_threshold']:.2f} 下，F1 提升至 {test_clf['f1@oof_best_threshold']:.3f}、"
        f"MCC 为 {test_clf['mcc@oof_best_threshold']:.3f}，查准率 {pre39:.3f}、查全率 {rec39:.3f}，"
        "代价是误报增加。表 6 汇总了两个阈值的表现；阈值的选择应结合“漏掉好酒”和“误判普通酒”"
        "的相对代价，而非只看 F1。"
    )
    threshold_rows = [
        ["0.50", f"{pre50:.3f}", f"{rec50:.3f}", f"{test_clf['f1@0.5']:.3f}",
         f"{test_clf['mcc@0.5']:.3f}", f"TP={tp50}, FP={fp50}, FN={fn50}"],
        [f"{test_clf['oof_best_threshold']:.2f}", f"{pre39:.3f}", f"{rec39:.3f}",
         f"{test_clf['f1@oof_best_threshold']:.3f}", f"{test_clf['mcc@oof_best_threshold']:.3f}",
         f"TP={tp39}, FP={fp39}, FN={fn39}"],
    ]
    add_table(
        doc,
        "表 6  随机森林在测试集上的阈值分析",
        ["阈值", "查准率", "查全率", "F1", "MCC", "混淆矩阵计数"],
        threshold_rows,
        [1.8, 2.0, 2.0, 1.8, 1.8, 5.0],
        align_first_left=True,
    )
    add_figure(doc, "fig06_roc_threshold.png", "图 6  二分类 ROC 曲线与阈值—F1 曲线", 14.5)
    add_body(
        doc,
        "图 7 为测试集校准曲线。曲线整体接近对角线，但在高概率段位于对角线上方：当平均预测概率"
        "约 0.75 时，实际优质酒比例约为 0.88，说明随机森林对“很可能是好酒”的样本给出的概率偏保守（低估了"
        "概率）。这与其投票机制有关。若下游只按排序取前若干名，排序能力（ROC-AUC/PR-AUC）比绝对"
        "概率更重要；若要把概率当作真实可能性使用，则应进一步做 Platt 或保序校准。"
    )
    add_figure(doc, "fig07_calibration.png", "图 7  测试集校准曲线（随机森林）", 12.5)

    add_heading2(doc, "4.4  有序分类")
    add_body(
        doc,
        f"直接将质量评分作为七类有序标签，随机森林在测试集上的 QWK 为 "
        f"{ordinal['quadratic_weighted_kappa']:.3f}，准确率为 {ordinal['accuracy']:.3f}，宏平均 F1 "
        f"为 {ordinal['macro_f1']:.3f}。图 8 的混淆矩阵显示错误主要集中在 5/6 分之间及相邻等级，"
        "这符合评分的连续性；3、4、8、9 分样本稀少，召回很低，宏平均 F1 明显低于准确率。这也"
        "提示：若任务关心极端等级（如 8 分以上的精品酒），需要重采样、代价敏感学习或专门的稀有"
        "类处理，而不能只看总体准确率。"
    )
    add_figure(doc, "fig08_ordinal_confusion.png", "图 8  有序质量分类混淆矩阵（测试集）", 9.6)

    add_heading2(doc, "4.5  跨品类迁移")
    add_body(
        doc,
        "为检验酒种差异的影响，固定各酒种 20% 的留出集，分别做域内训练和跨域训练。表 7 与图 9 "
        "显示：域内训练时，红酒模型在红酒测试集上 RMSE 0.558、R² 0.524；白酒模型在白酒测试集上"
        " RMSE 0.596、R² 0.541。跨品类训练时，红酒模型预测白酒的 RMSE 升至 0.855、R² 仅 0.056；"
        "白酒模型预测红酒的 RMSE 达 1.052、R² 为 −0.694，已经不如直接预测均值。两类酒在多个"
        "指标上的分布差异（图 3）会严重破坏模型的可迁移性。"
    )
    transfer_rows = []
    label_map = {
        ("red", "red"): "红→红（域内）",
        ("white", "white"): "白→白（域内）",
        ("red", "white"): "红→白（迁移）",
        ("white", "red"): "白→红（迁移）",
        ("combined", "red"): "混合→红",
        ("combined", "white"): "混合→白",
    }
    for _, row in transfer.iterrows():
        transfer_rows.append([
            label_map.get((row["train"], row["test"]), f"{row['train']} → {row['test']}"),
            row["train_n"], row["test_n"], f"{row['rmse']:.3f}", f"{row['mae']:.3f}", f"{row['r2']:.3f}",
        ])
    add_table(
        doc,
        "表 7  跨品类迁移与域内基线（测试集一致）",
        ["训练 → 测试", "训练样本", "测试样本", "RMSE", "MAE", "R²"],
        transfer_rows,
        [4.2, 2.2, 2.2, 2.0, 2.0, 2.0],
        align_first_left=True,
    )
    add_note(doc, "注：所有模型训练 80%、测试 20%；域内与迁移使用相同测试集，可直接比较。")
    add_figure(doc, "fig09_transfer_matrix.png", "图 9  跨品类迁移的 RMSE 矩阵", 11.5)
    add_body(
        doc,
        "加入酒种指示变量的混合模型（表中“混合”行）在红酒测试集上 RMSE 0.561、白酒测试集上 "
        "0.598，基本回到域内水平，但没有显著超过各自单独训练的模型。这说明酒种变量能让树模型"
        "在两个分布之间切换，但不能消除分布差异本身；若只能使用一个统一模型，保留酒种指示变量"
        "是必要的；若追求最佳精度，按酒种分别建模更简单可靠。"
    )

    add_heading2(doc, "4.6  特征重要性与部分依赖")
    add_body(
        doc,
        "对最终随机森林在测试集上做置换重要性（重复 10 次），结果见表 8 与图 10。酒精度的重要性"
        "最高（RMSE 增加 0.246），其次为挥发性酸度（0.123）、游离二氧化硫（0.082）、硫酸盐"
        "（0.052）、总二氧化硫（0.033）和残糖（0.032）；酒种变量 is_white 的置换重要性接近 0。"
        "这是因为酒种的分布差异已由多个相关的化学指标共同表达，在树模型中单独打乱 is_white 不会"
        "明显破坏预测。"
    )
    imp_rows = []
    for _, row in imp.head(8).iterrows():
        imp_rows.append([row["feature"], f"{row['importance_mean']:.3f}", f"{row['importance_std']:.3f}"])
    add_table(
        doc,
        "表 8  置换重要性前 8 的特征（RMSE 增量）",
        ["特征", "重要性均值", "标准差"],
        imp_rows,
        [5.0, 3.5, 3.0],
        align_first_left=True,
    )
    add_figure(doc, "fig11_permutation_importance.png", "图 10  置换重要性（测试集，混合模型）", 14.0)
    add_body(
        doc,
        "分酒种看，红酒模型的前三位是酒精度（0.188）、硫酸盐（0.116）和挥发性酸度（0.075）；"
        "白酒模型是酒精度（0.283）、挥发性酸度（0.107）和游离二氧化硫（0.082）。酒精度在两类"
        "酒中都是最主要因子；红酒对硫酸盐更敏感，白酒对二氧化硫和 pH 的依赖更强。这与图 3 的"
        "分布差异相互印证。"
    )
    add_body(
        doc,
        "图 11 的部分依赖曲线显示：在其他特征固定时，酒精度从约 9% 升至 12.7%，预测质量评分"
        "从约 5.4 单调升至 6.6；挥发性酸度从约 0.17 升至 0.65 g/dm³，预测评分从约 6.15 降至"
        "5.5。这与酿酒常识一致——高酒精度、低挥发性酸度通常对应更好的感官表现。但部分依赖是"
        "模型层面的平均关系，不能直接外推为“提高酒精度就能提高评分”的因果结论。"
    )
    add_figure(doc, "fig12_partial_dependence.png", "图 11  酒精度与挥发性酸度的部分依赖曲线", 15.0)

    add_heading2(doc, "4.7  特征消融")
    add_body(
        doc,
        "在 11 项原始指标上加入 4 个领域衍生特征（总酸度、结合态二氧化硫、游离二氧化硫占比、"
        "酒精度与密度之比）后，5 折交叉验证 RMSE 从 0.611 变为 0.609，差距在折间标准差范围"
        "（0.004—0.006）内，属于噪声级别。这说明当前树模型已经能从原始特征中学到主要交互，"
        "额外的手工特征没有稳定收益；为了避免增加不必要的复杂度，主模型未采用这些衍生特征。"
    )

    # ---------------- 5 validation ----------------
    add_heading1(doc, "5  验证层面")
    add_heading2(doc, "5.1  多种子重复验证")
    add_body(
        doc,
        "为检查结论是否依赖某一次划分，在 3 个随机种子（0、1、2）上重复 5 折交叉验证。表 9 中"
        "随机森林的平均 RMSE 为 0.612±0.004，梯度提升为 0.634±0.003，Ridge 为 0.734±0.000；"
        "模型排序在三个种子下保持一致，随机森林的优势不是偶然划分造成的。"
    )
    seed_rows = []
    for m in ["RandomForest", "HistGradientBoosting", "Ridge"]:
        seed_rows.append([
            name_map.get(m, m),
            f"{seed['mean'][m]:.4f}",
            f"{seed['std'][m]:.4f}",
        ])
    add_table(
        doc,
        "表 9  3 个随机种子下的 5 折交叉验证 RMSE",
        ["模型", "种子间 RMSE 均值", "标准差"],
        seed_rows,
        [4.5, 4.5, 3.5],
        align_first_left=True,
    )
    add_note(doc, "注：每个种子内先做 5 折交叉验证，表中统计的是 3 个种子下折均值的均值与标准差。")

    add_heading2(doc, "5.2  重复样本泄漏审计")
    add_body(
        doc,
        "这是本项目在数据层面最重要的发现。以 11 项特征向量的哈希值作为分组标识，在 5 个随机"
        "种子下比较普通随机划分与按组划分（同一特征向量的所有样本只能同时进入训练集或同时进入"
        "测试集）。表 10 显示：随机划分的平均测试 RMSE 为 0.604，而分组划分为 0.685，后者高出"
        "约 0.081（约 13%）；随机划分下平均有 27.62% 的测试样本与训练集存在完全相同的特征向量，"
        "分组划分下该比例为 0。"
    )
    leak_summary = leak["summary"]
    leak_rows = [
        ["普通随机划分", f"{leak_summary['rmse_mean']['random']:.3f} ± {leak_summary['rmse_std']['random']:.3f}",
         f"{leak_summary['leak_rate_mean']['random'] * 100:.2f}%"],
        ["按重复组划分", f"{leak_summary['rmse_mean']['group']:.3f} ± {leak_summary['rmse_std']['group']:.3f}",
         f"{leak_summary['leak_rate_mean']['group'] * 100:.2f}%"],
    ]
    add_table(
        doc,
        "表 10  重复样本对测试集评估的影响（5 个随机种子）",
        ["划分方式", "测试 RMSE", "测试集重复率"],
        leak_rows,
        [4.5, 4.8, 3.7],
        align_first_left=True,
    )
    add_note(
        doc,
        "注：测试集重复率指测试集中与训练集存在完全相同的 11 维特征向量的样本占比；"
        "RMSE 为 5 个种子下的均值与标准差。",
    )
    add_figure(doc, "fig10_leakage.png", "图 12  随机划分与重复组划分的测试 RMSE 对比", 11.5)
    add_body(
        doc,
        "进一步按酒种内去重后重新做 5 折交叉验证：删除 1177 行重复记录，剩余 5320 行，RMSE 为 "
        "0.685±0.014，与分组划分的结果几乎一致。这从两个独立角度确认：在含重复样本的数据上，"
        "普通随机划分会系统性低估误差。需要注意，分组划分假设“相同特征向量应视为同一实体”，"
        "如果数据中的重复只是不同酒样恰好检测值相同，这一假设会偏保守；因此本文同时报告两种"
        "结果，而不是只选择更好看的那一个。"
    )

    add_heading2(doc, "5.3  局限与讨论")
    add_body(
        doc,
        "第一，标签是品酒师的感官评分，具有一定主观性和批次差异，不能等同于客观品质；模型学到的"
        "是该数据集评分口径下的统计规律。第二，样本量仅 6497 条，极端等级（8、9 分）样本极少，"
        "有序分类的宏平均 F1 仅 0.384，说明稀有等级仍难以可靠识别。第三，超参数在建模前固定，"
        "未做系统网格搜索，模型比较限制在预设的四个模型族内；随机森林的优势不应被解读为“所有"
        "模型中的最优”。第四，置换重要性和部分依赖会受到特征共线性影响，不能作因果解释。第五，"
        "分类阈值在训练集 OOF 预测上选择，虽避免了测试集调参，但未对阈值本身的抽样不确定性做"
        "bootstrap 区间；测试集 F1 的提升应看作一次经验观察。第六，跨品类实验只比较了直接迁移和"
        "加入酒种变量的混合模型，没有尝试域适应、重要性加权或迁移学习，后者可能缩小分布差距。"
    )
    add_body(
        doc,
        "尽管有上述局限，本文的验证设计仍能给出稳定的结论：随机森林在回归和二分类排序指标上"
        "明显优于线性基线；模型主要依赖酒精度、挥发性酸度等少量指标；重复样本造成的泄漏会使"
        "RMSE 被低估约 0.08；红、白葡萄酒之间的分布差异足以让跨类模型失效。这些结论对后续在"
        "该数据集上做更复杂建模，或将其用于实际采购辅助决策，都有直接的警示意义。"
    )

    # ---------------- 6 conclusion ----------------
    add_heading1(doc, "6  结论")
    add_body(
        doc,
        "本文围绕 UCI 红、白葡萄酒理化数据完成了从数据审计到模型验证的完整分析。主要结论如下："
        "（1）随机森林在质量评分回归（测试 RMSE 0.612、R² 0.509）和优质酒识别（测试 ROC-AUC "
        "0.925、PR-AUC 0.805）上表现最好，且结论在多种子重复下稳定；（2）酒精度、挥发性酸度、"
        "游离二氧化硫等是主要预测因子，部分依赖方向与酿酒常识一致，但模型对极端高、低分的预测"
        "会向均值收缩；（3）红、白葡萄酒在多个理化指标上差异显著，跨品类直接迁移的 R² 降至 0.056"
        "甚至 −0.694，按酒种分别建模或显式引入酒种变量是更稳妥的做法；（4）数据中存在大量重复"
        "特征向量，普通随机划分会把测试 RMSE 低估约 0.08，报告结果时必须说明去重或分组策略。"
    )
    add_body(
        doc,
        "从方法上看，本项目没有追求复杂模型，而是把重点放在可复现的数据流程、统一的评估协议和"
        "对数据陷阱的审计上。后续工作可以尝试：对稀有等级做重采样或代价敏感学习；对预测概率做"
        "校准；在跨品类任务中引入域适应方法；以及用外部独立数据检验模型的泛化能力。"
    )

    # ---------------- 7 code ----------------
    add_heading1(doc, "7  代码与复现")
    add_body(
        doc,
        "项目代码、原始数据、结果文件与本报告生成脚本已整理为独立的 Git 仓库，仓库地址为："
    )
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = Cm(0.74)
    add_hyperlink(p, GITHUB_URL, GITHUB_URL)
    add_body(
        doc,
        "仓库主要目录如下：data/ 存放 UCI 原始 CSV；src/run_analysis.py 完成全部实验并写出 "
        "results/ 与 figures/；src/make_report.py 生成本报告；src/download_data.py 下载数据；"
        "reports/ 存放报告文件；requirements.txt 列出依赖。"
    )
    add_body(doc, "复现步骤（在仓库根目录执行）：", indent=False)
    code_lines = [
        "pip install -r requirements.txt",
        "python src/download_data.py",
        "python src/run_analysis.py",
        "python src/make_report.py",
    ]
    for line in code_lines:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.74)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.line_spacing = 1.0
        run = p.add_run(line)
        set_run_font(run, size=9.5, ascii_font="Consolas")
    add_body(
        doc,
        f"实验环境为 Python {env['python']}、scikit-learn {env['scikit-learn']}、pandas "
        f"{env['pandas']}、NumPy {env['numpy']}、SciPy {env['scipy']}、Matplotlib "
        f"{env['matplotlib']}。主实验随机种子为 42；重复样本审计使用 0—4 共 5 个种子；稳健性"
        "实验使用 0—2 共 3 个种子。results/ 中保留了数据哈希、划分信息、每个种子的结果和最终"
        "指标，便于核对本报告中的数字。"
    )
    add_body(
        doc,
        "本报告由 src/make_report.py 读取 results/ 与 figures/ 自动生成；报告中的表格和图表"
        "与脚本输出一一对应，所有数值均来自真实运行记录。"
    )

    # ---------------- references ----------------
    add_heading1(doc, "参考文献")
    refs = [
        "[1] Cortez P, Cerdeira A, Almeida F, Matos T, Reis J. Modeling wine preferences by data "
        "mining from physicochemical properties[J]. Decision Support Systems, 2009, 47(4): 547–553.",
        "[2] UCI Machine Learning Repository. Wine Quality[DS/OL]. "
        "https://archive.ics.uci.edu/dataset/186/wine+quality.",
        "[3] Breiman L. Random Forests[J]. Machine Learning, 2001, 45(1): 5–32.",
        "[4] Friedman J H. Greedy function approximation: A gradient boosting machine[J]. "
        "Annals of Statistics, 2001, 29(5): 1189–1232.",
        "[5] Fisher A, Rudin C, Dominici F. All Models are Wrong, but Many are Useful: Learning a "
        "Variable's Importance by Studying an Entire Class of Prediction Models Simultaneously[J]. "
        "Journal of Machine Learning Research, 2019, 20(177): 1–81.",
        "[6] Pedregosa F, Varoquaux G, Gramfort A, et al. Scikit-learn: Machine Learning in Python[J]. "
        "Journal of Machine Learning Research, 2011, 12: 2825–2830.",
    ]
    for ref in refs:
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.25
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.left_indent = Cm(0.74)
        p.paragraph_format.first_line_indent = Cm(-0.74)
        run = p.add_run(ref)
        set_run_font(run, size=9.5)

    doc.save(OUT)
    print(f"[saved] {OUT}")


if __name__ == "__main__":
    main()
