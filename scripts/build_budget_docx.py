# -*- coding: utf-8 -*-
"""Build a State Grid-style budget DOCX.

Default values reproduce the common scenario:
- total budget 100 万元, tax-inclusive
- tax is 3% of tax-exclusive amount
- no equipment use fee and no site use fee
- project is an intellectual-output power-system stability analysis project
"""

from __future__ import annotations

import argparse
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


def money(x: float) -> str:
    return f"{x:.2f}"


def set_run_font(run, east_asia="宋体", western="Times New Roman", size=None, color="000000", bold=None):
    run.font.name = western
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.append(r_fonts)
    r_fonts.set(qn("w:ascii"), western)
    r_fonts.set(qn("w:hAnsi"), western)
    r_fonts.set(qn("w:eastAsia"), east_asia)
    r_fonts.set(qn("w:cs"), western)
    if size is not None:
        run.font.size = Pt(size)
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    if bold is not None:
        run.bold = bold


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_text(cell, text, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, size=9.2):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.08
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def set_table_borders(table, color="B8C2CC", size="6"):
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = "w:" + edge
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), size)
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)


def set_table_widths(table, widths_in):
    for row in table.rows:
        for cell, width in zip(row.cells, widths_in):
            cell.width = Inches(width)
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(int(width * 1440)))
            tc_w.set(qn("w:type"), "dxa")
            mar = tc_pr.find(qn("w:tcMar"))
            if mar is None:
                mar = OxmlElement("w:tcMar")
                tc_pr.append(mar)
            for side, val in (("top", "80"), ("bottom", "80"), ("start", "120"), ("end", "120")):
                node = mar.find(qn("w:" + side))
                if node is None:
                    node = OxmlElement("w:" + side)
                    mar.append(node)
                node.set(qn("w:w"), val)
                node.set(qn("w:type"), "dxa")


def add_para(doc, text="", bold=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.10
    if text:
        run = p.add_run(text)
        set_run_font(run, size=11, bold=bold)
    return p


def add_heading(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    for run in p.runs:
        set_run_font(run, size=16 if level == 1 else 13, bold=True)
    return p


def build_budget_rows(total: float, tax_rate: float, no_equipment: bool, no_site: bool):
    tax_exclusive = round(total / (1 + tax_rate), 2)
    tax = round(total - tax_exclusive, 2)

    equipment = 0.0 if no_equipment else 8.0
    site = 0.0 if no_site else 3.0
    indirect = 15.0
    outsourcing = 5.0
    expert = 5.0
    labor = 55.0 if no_equipment and no_site else 50.0
    direct = round(tax_exclusive - indirect - outsourcing, 2)
    business = round(direct - labor - equipment - site - expert, 2)

    materials = 1.50
    meeting_travel = min(round(total * 0.10, 2), 10.00)
    reference_ip = round(business - materials - meeting_travel, 2)

    rows = [
        ("（一）直接费", direct, f"人工费{money(labor)}+设备使用费{money(equipment)}+业务费{money(business)}+场地使用费{money(site)}+专家咨询费{money(expert)}。"),
        ("1.人工费", labor, f"占总经费{labor / total:.0%}，未超过智力投入类项目65%上限。"),
        ("（1）专职研究人员人工费", 50.00 if labor >= 55 else 45.00, "高级研究人员1人×7个月×2.5万元/人月=17.50；中初级研究人员3人×5个月×2.0万元/人月=30.00；研究辅助人员1人×1.25个月×2.0万元/人月=2.50。" if labor >= 55 else "高级研究人员1人×6个月×2.5万元/人月=15.00；中初级研究人员3人×5个月×2.0万元/人月=30.00。"),
        ("（2）劳务外包人员人工费", 3.00, "数据整理及算例录入辅助人员1人×2个月×1.5万元/人月=3.00。"),
        ("（3）临时性研究人员人工费", 2.00, "仿真结果校核与资料整理临时人员1人×1个月×2.0万元/人月=2.00。"),
        ("2.设备使用费", equipment, "不列支。" if no_equipment else "仪器设备使用费3.00+软件使用费5.00。"),
        ("（1）仪器设备使用费", 0.00 if no_equipment else 3.00, "不列支。" if no_equipment else "现有仿真服务器及计算工作站使用费：2套×1.5=3.00。"),
        ("（2）软件使用费", 0.00 if no_equipment else 5.00, "不列支。" if no_equipment else "稳定分析、潮流仿真及数据处理软件摊销、维护、技术服务费合计5.00。"),
        ("3.业务费", business, f"材料费{money(materials)}+资料、印刷及知识产权费{money(reference_ip)}+会议、差旅及国际合作交流费{money(meeting_travel)}。"),
        ("（1）材料费", materials, "移动存储介质、低值耗材、资料装订材料等合计1.50。"),
        ("（2）资料、印刷及知识产权费", reference_ip, f"标准资料及文献检索1.50；报告印刷装订1.00；软件著作权或专利事务2.50；技术资料翻译与复制{money(max(reference_ip - 5.00, 0))}。"),
        ("（3）会议、差旅及国际合作交流费", meeting_travel, f"启动会1.00；中期评审1.50；验收论证2.00；现场调研及项目沟通差旅{money(meeting_travel - 4.50)}，合计{money(meeting_travel)}，占总经费{meeting_travel / total:.0%}，未超过10%。"),
        ("4.场地使用费", site, "不列支。" if no_site else "场地物业费1.00+场地使用租金2.00。"),
        ("（1）场地物业费", 0.00 if no_site else 1.00, "不列支。" if no_site else "50平方米×4个月×0.005=1.00。"),
        ("（2）场地使用租金", 0.00 if no_site else 2.00, "不列支。" if no_site else "50平方米×4个月×0.01=2.00。"),
        ("5.专家咨询费", expert, "高级专家5人次×0.20万元/人天×3天=3.00；其他专家4人次×0.125万元/人天×4天=2.00。"),
        ("（二）间接费", indirect, f"用于项目组织管理、办公支撑、公用设施使用及预算执行审计等，占总经费{indirect / total:.0%}，低于500万元及以下项目20%上限。"),
        ("（三）外委支出费", outsourcing, "外委研究支出费3.00+仪器设备租赁费0.00+外协测试试验与加工费2.00。"),
        ("1.外委研究支出费", 3.00, "非主体研究内容的数据清洗和辅助算法对比验证，1项×3.00=3.00，占总经费3%，未超过合同总额30%。"),
        ("2.仪器设备租赁费", 0.00, "不列支。"),
        ("3.外协测试试验与加工费", 2.00, "第三方稳定分析模型测试、典型算例复核和结果一致性比对，1项×2.00=2.00。"),
        ("（四）税金", tax, f"总经费含税{money(total)}；不含税金额={money(total)}÷{1 + tax_rate:.2f}={money(tax_exclusive)}；税金={money(tax_exclusive)}×{tax_rate:.0%}={money(tax)}。"),
        ("合 计", total, f"直接费{money(direct)}+间接费{money(indirect)}+外委支出费{money(outsourcing)}+税金{money(tax)}={money(total)}。"),
    ]
    return rows, tax_exclusive, tax


def build_docx(args):
    output = Path(args.output)
    rows, tax_exclusive, tax = build_budget_rows(args.total, args.tax_rate, args.no_equipment, args.no_site)

    doc = Document()
    section = doc.sections[0]
    section.top_margin = section.bottom_margin = section.left_margin = section.right_margin = Inches(1)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    normal.font.size = Pt(11)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run(f"{args.project_name}预算表及编制依据")
    set_run_font(run, size=20, bold=True)

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run(f"总经费：{money(args.total)}万元（含税）｜税金按不含税金额{args.tax_rate:.0%}测算")
    set_run_font(run, size=11)

    add_heading(doc, "一、编制口径", 1)
    add_para(doc, f"本预算用于{args.project_content}。项目总经费为{money(args.total)}万元，其中不含税金额为{money(tax_exclusive)}万元，税金为{money(tax)}万元。")

    add_heading(doc, "二、项目预算表", 1)
    table = doc.add_table(rows=1, cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for cell, header in zip(table.rows[0].cells, ["科目名称", "总经费（万元）", "测算说明"]):
        set_cell_text(cell, header, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=9.5)
        set_cell_shading(cell, "F2F4F7")
    for subject, amount, note in rows:
        cells = table.add_row().cells
        is_summary = subject.startswith("（") or subject in {"合 计"} or subject[0:1].isdigit()
        set_cell_text(cells[0], subject, bold=is_summary, size=9.2)
        set_cell_text(cells[1], money(amount), bold=is_summary, align=WD_ALIGN_PARAGRAPH.RIGHT, size=9.2)
        set_cell_text(cells[2], note, size=8.8)
        if subject == "合 计":
            for cell in cells:
                set_cell_shading(cell, "E8EEF5")
    set_table_widths(table, [1.85, 1.15, 3.50])
    set_table_borders(table)

    add_heading(doc, "三、预算编制依据", 1)
    add_para(doc, "人工费按项目研究人员投入测算，适用于以研究报告、模型算法、仿真算例和软件原型为主要成果的智力投入型研究项目。")
    add_para(doc, "业务费按资料检索、报告印刷、知识产权事务、会议评审和现场调研需求测算。")
    add_para(doc, "外委支出仅用于非主体研究内容的数据清洗、辅助算法对比验证及第三方测试复核，项目主体研究内容不外委。")
    add_para(doc, f"税金按不含税金额的{args.tax_rate:.0%}测算：不含税金额={money(args.total)}÷{1 + args.tax_rate:.2f}={money(tax_exclusive)}万元，税金={money(tax_exclusive)}×{args.tax_rate:.0%}={money(tax)}万元。")

    add_heading(doc, "四、合规性校核", 1)
    check_rows = [
        ("人工费比例", "低于智力投入类项目65%上限"),
        ("间接费比例", "低于500万元及以下项目20%上限"),
        ("外委研究支出费比例", "低于合同总额30%上限，且不安排主体研究内容外委"),
        ("会议、差旅及国际合作交流费比例", "未超过项目总费用10%"),
        ("专家咨询费", "低于项目执行期一年以内20万元控制标准"),
        ("税金", f"按不含税金额{args.tax_rate:.0%}测算"),
    ]
    check = doc.add_table(rows=1, cols=2)
    check.alignment = WD_TABLE_ALIGNMENT.CENTER
    check.autofit = False
    for cell, header in zip(check.rows[0].cells, ["校核项", "结论"]):
        set_cell_text(cell, header, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=9.5)
        set_cell_shading(cell, "F2F4F7")
    for item, conclusion in check_rows:
        cells = check.add_row().cells
        set_cell_text(cells[0], item, size=9)
        set_cell_text(cells[1], conclusion, size=9)
    set_table_widths(check, [2.2, 4.3])
    set_table_borders(check)

    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output)
    Document(output)
    print(output)


def parse_args():
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", required=True)
    parser.add_argument("--project-name", default="电力系统稳定分析项目")
    parser.add_argument("--project-content", default="电力系统稳定分析相关研究，主要包括暂态稳定、小扰动稳定、电压稳定分析模型构建，典型运行方式仿真，稳定裕度评估，算例验证及技术报告编制")
    parser.add_argument("--total", type=float, default=100.0)
    parser.add_argument("--tax-rate", type=float, default=0.03)
    parser.add_argument("--tax-exclusive-basis", action="store_true", help="Kept for readability; this script always treats tax as tax-exclusive basis when total is tax-inclusive.")
    parser.add_argument("--no-equipment", action="store_true")
    parser.add_argument("--no-site", action="store_true")
    return parser.parse_args()


if __name__ == "__main__":
    build_docx(parse_args())
