from pathlib import Path

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn


def create_experiment_template(output_path: str = ""):
    """生成实验报告模板，使用英文占位符，与 docxtpl_renderer.py 对齐"""
    if not output_path:
        output_path = str(Path(__file__).resolve().parent.parent / "template.docx")

    doc = Document()

    # 页面设置
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3.18)
    section.right_margin = Cm(3.18)

    style = doc.styles["Normal"]
    font = style.font
    font.name = "宋体"
    font.size = Pt(12)
    style.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

    def _format_run(run, font_name: str = "宋体", size: int = 12, underline: bool = False):
        run.font.size = Pt(size)
        run.font.name = font_name
        run.font.underline = underline
        run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
        return run

    def _add_labeled_field(paragraph, label: str, placeholder: str, width: int):
        _format_run(paragraph.add_run(label))
        _format_run(paragraph.add_run(f"  {{{{ {placeholder} }}}}".ljust(width)), underline=True)

    # 标题
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("{{ school_title }}")
    run.bold = True
    run.font.size = Pt(16)
    run.font.name = "黑体"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")

    doc.add_paragraph()

    # 信息区
    info_rows = [
        [("课程名称：", "course_name", 24), ("提交日期：", "submit_date", 18), ("成绩评定：", "grade", 16)],
        [("实验项目名称：", "experiment_name", 34), ("指导教师：", "teacher", 18)],
        [("学生姓名：", "student_name", 16), ("学号：", "student_id", 16), ("专业班级：", "class_name", 18)],
        [("实验类型：", "experiment_type", 16), ("实验地点：", "location", 22), ("实验时间：", "experiment_date", 20)],
    ]

    for row in info_rows:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(4)
        for idx, (label, placeholder, width) in enumerate(row):
            if idx:
                p.add_run("    ")
            _add_labeled_field(p, label, placeholder, width)

    doc.add_paragraph()

    # Optional declaration, filled only when RAG finds a declaration chunk.
    p = doc.add_paragraph()
    run = p.add_run("{{ experiment_declaration }}")
    run.font.size = Pt(12)
    run.font.name = "SimSun"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "SimSun")

    doc.add_paragraph()
    doc.add_paragraph()

    # 正文
    sections_def = [
        ("Heading 1", "一、实验总体说明"),
        ("Heading 2", "1. 实验目的"),
        ("Normal", "{{ purpose }}"),
        ("Heading 2", "2. 实验环境"),
        ("Normal", "{{ environment }}"),
        ("Heading 1", "二、实验步骤与实验结果"),
        ("Heading 2", "1. 题目概述"),
        ("Normal", "{{ overview }}"),
        ("Heading 2", "2. 解题思路"),
        ("Normal", "{{ approach }}"),
        ("Heading 2", "3. 程序实现"),
        ("Normal", "{{ implementation }}"),
        ("Heading 2", "4. 关键代码片段"),
        ("Normal", "{{ key_code }}"),
        ("Heading 2", "5. 实验结果"),
        ("Normal", "{{ result }}"),
        ("Normal", "{{ exp_image_1 }}"),
        ("Normal", "{{ exp_image_2 }}"),
        ("Normal", "{{ exp_image_3 }}"),
        ("Normal", "{{ exp_image_4 }}"),
        ("Normal", "{{ exp_image_5 }}"),
        ("Normal", "{{ exp_image_6 }}"),
        ("Normal", "{{ exp_image_7 }}"),
        ("Normal", "{{ exp_image_8 }}"),
        ("Heading 2", "6. 结果分析"),
        ("Normal", "{{ analysis }}"),
        ("Heading 1", "三、实验总结"),
        ("Normal", "{{ conclusion }}"),
    ]

    for style_name, text in sections_def:
        p = doc.add_paragraph(text, style=style_name)
        for run in p.runs:
            if style_name.startswith("Heading"):
                run.font.name = "黑体"
                run._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
            else:
                run.font.name = "宋体"
                run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

    doc.save(output_path)
    print(f"模板已生成: {output_path}")
    return output_path


if __name__ == "__main__":
    create_experiment_template()
