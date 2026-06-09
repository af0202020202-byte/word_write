from pathlib import Path
from typing import Dict, List, Optional, Tuple

from docx import Document
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph


class CourseTemplateNormalizer:
    """Convert ordinary course-design example templates into docxtpl templates."""

    COVER_REPLACEMENTS: Dict[str, str] = {
        "你的题目": "{{ project_name }}",
        "你的学号": "{{ student_id }}",
        "你的姓名": "{{ student_name }}",
        "指导教师姓名": "{{ teacher }}",
    }

    BLOCK_MARKERS: List[Tuple[str, str]] = [
        ("1. 需求分析", "{{ requirement_analysis }}"),
        ("2. 总体设计", "{{ system_design }}"),
        ("2.1 主要数据结构", "{{ database_design }}"),
        ("2.2 软件结构", "{{ architecture_design }}"),
        ("3. 详细设计", "{{ implementation_detail }}"),
        ("4. 程序界面", "{{ ui_design }}"),
        ("5. 测试模块", "{{ test_plan }}"),
        ("5.1 测试目的", "{{ test_plan }}"),
        ("5.2 测试环境", "{{ development_environment }}"),
        ("5.3 测试内容", "{{ test_plan }}"),
        ("5.3 测试内容及测试用例", "{{ test_plan }}"),
        ("5.4 测试结果", "{{ test_result }}"),
        ("6. 总结", "{{ summary }}"),
        ("参考文献", "{{ references }}"),
    ]

    TABLE_ROW_PLACEHOLDERS: Dict[str, str] = {
        "目的": "{{ purpose }}",
        "主要参考资料": "{{ references }}",
    }

    PROGRESS_PLACEHOLDERS = [
        "{{ progress_1 }}",
        "{{ progress_2 }}",
        "{{ progress_3 }}",
        "{{ progress_4 }}",
    ]

    DETECT_MARKERS = (
        "课程设计报告",
        "课程设计任务书",
        "你的题目",
        "示例如下",
        "书籍信息管理程序",
    )

    @classmethod
    def normalize_if_course_template(cls, source_path: str, target_path: str) -> bool:
        source = Path(source_path)
        target = Path(target_path)
        doc = Document(str(source))
        if not cls._looks_like_course_template(doc):
            return False

        changed = False
        changed |= cls._replace_cover_text(doc)
        changed |= cls._replace_body_blocks(doc)
        changed |= cls._replace_task_tables(doc)

        if changed:
            target.parent.mkdir(parents=True, exist_ok=True)
            doc.save(str(target))
        return changed

    @classmethod
    def _looks_like_course_template(cls, doc) -> bool:
        text = "\n".join(p.text for p in doc.paragraphs)
        text += "\n" + "\n".join(
            cell.text for table in doc.tables for row in table.rows for cell in row.cells
        )
        return any(marker in text for marker in cls.DETECT_MARKERS)

    @classmethod
    def _replace_cover_text(cls, doc) -> bool:
        changed = False
        for paragraph in doc.paragraphs:
            text = paragraph.text
            new_text = text
            for old, new in cls.COVER_REPLACEMENTS.items():
                new_text = new_text.replace(old, new)
            if new_text != text:
                cls._set_paragraph_text(paragraph, new_text)
                changed = True
        return changed

    @classmethod
    def _replace_body_blocks(cls, doc) -> bool:
        changed = False
        while True:
            paragraphs = list(doc.paragraphs)
            found = cls._find_block_markers(paragraphs)
            replaced_one = False
            for pos, (start_idx, _marker, placeholder) in enumerate(found):
                end_idx = found[pos + 1][0] if pos + 1 < len(found) else len(paragraphs)
                body_text = "\n".join(p.text for p in paragraphs[start_idx + 1 : end_idx])
                if placeholder in body_text:
                    continue
                if not cls._should_replace_block(body_text):
                    continue
                cls._replace_paragraph_block(paragraphs[start_idx], paragraphs[start_idx + 1 : end_idx], placeholder)
                changed = True
                replaced_one = True
                break
            if not replaced_one:
                break
        return changed

    @classmethod
    def _find_block_markers(cls, paragraphs) -> List[Tuple[int, str, str]]:
        found = []
        for idx, paragraph in enumerate(paragraphs):
            text = paragraph.text.strip()
            for marker, placeholder in cls.BLOCK_MARKERS:
                if text == marker or text.startswith(marker + " "):
                    found.append((idx, marker, placeholder))
                    break
        return found

    @staticmethod
    def _should_replace_block(text: str) -> bool:
        if not text.strip():
            return True
        markers = ("示例如下", "书籍信息", "BookInfo", "Book.txt", "主界面略", "添加书籍信息界面略", "总结课程设计中")
        return any(marker in text for marker in markers)

    @classmethod
    def _replace_task_tables(cls, doc) -> bool:
        changed = False
        for table in doc.tables:
            progress_index = 0
            for row in table.rows:
                cells = row.cells
                if not cells:
                    continue
                label = cells[0].text.replace("\n", "").strip()
                if label in cls.TABLE_ROW_PLACEHOLDERS:
                    changed |= cls._set_row_value(cells, cls.TABLE_ROW_PLACEHOLDERS[label])
                    continue
                if "进度安排" in label and len(cells) >= 3:
                    if "工作内容" in cells[-1].text:
                        continue
                    if progress_index < len(cls.PROGRESS_PLACEHOLDERS):
                        changed |= cls._set_cell_text(cells[-1], cls.PROGRESS_PLACEHOLDERS[progress_index])
                        progress_index += 1
        return changed

    @classmethod
    def _replace_paragraph_block(cls, heading, body_paragraphs, placeholder: str) -> None:
        cls._insert_paragraph_after(heading, placeholder, style_name=cls._body_style_name(heading))
        for paragraph in body_paragraphs:
            cls._delete_paragraph(paragraph)

    @staticmethod
    def _insert_paragraph_after(paragraph, text: str, style_name: Optional[str] = None):
        new_p = OxmlElement("w:p")
        paragraph._p.addnext(new_p)
        new_para = Paragraph(new_p, paragraph._parent)
        if style_name:
            try:
                new_para.style = style_name
            except Exception:
                pass
        new_para.add_run(text)
        return new_para

    @staticmethod
    def _delete_paragraph(paragraph) -> None:
        element = paragraph._element
        parent = element.getparent()
        if parent is not None:
            parent.remove(element)

    @staticmethod
    def _set_paragraph_text(paragraph, text: str) -> None:
        for run in paragraph.runs:
            run.text = ""
        if paragraph.runs:
            paragraph.runs[0].text = text
        else:
            paragraph.add_run(text)

    @staticmethod
    def _body_style_name(heading) -> Optional[str]:
        try:
            return heading.style.name if heading.style else None
        except Exception:
            return None

    @classmethod
    def _set_row_value(cls, cells, text: str) -> bool:
        changed = False
        seen = set()
        for cell in cells[1:] if len(cells) > 1 else cells:
            marker = id(cell._tc)
            if marker in seen:
                continue
            seen.add(marker)
            changed |= cls._set_cell_text(cell, text)
        return changed

    @staticmethod
    def _set_cell_text(cell, text: str) -> bool:
        old = cell.text
        if old == text:
            return False
        cell.text = text
        return True
