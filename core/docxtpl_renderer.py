from pathlib import Path
from typing import Dict, Iterable, List, Optional, Set
import json
import re

from docxtpl import DocxTemplate, InlineImage
from docx.shared import Mm
from docx import Document
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph

from core.models import DocumentPlan
from core.rag import RAG
from core.render_utils import ensure_docx_filename, match_section_key, section_matches_placeholder, unique_path


class DocxTplRenderer:
    """Render a docxtpl Word template from a DocumentPlan.

    The renderer supports both the original experiment-report placeholders and
    larger course-design report placeholders. Unknown template variables are
    filled by matching them back to the plan instead of being left blank.
    """

    BODY_FIELDS: Dict[str, str] = {
        # Experiment report fields kept for backward compatibility.
        "purpose": "实验目的",
        "principle": "实验原理",
        "environment": "实验环境",
        "procedure": "实验步骤",
        "overview": "题目概述",
        "approach": "解题思路",
        "implementation": "程序实现",
        "key_code": "关键代码片段",
        "result": "实验结果",
        "analysis": "结果分析",
        "conclusion": "实验总结",
        # Course-design report fields.
        "abstract": "摘要",
        "keywords": "关键词",
        "background": "项目背景",
        "requirement_analysis": "需求分析",
        "feasibility_analysis": "可行性分析",
        "system_design": "系统设计",
        "architecture_design": "系统架构设计",
        "module_design": "功能模块设计",
        "database_design": "数据库设计",
        "ui_design": "界面设计",
        "development_environment": "开发环境",
        "implementation_detail": "详细实现",
        "core_code": "核心代码说明",
        "test_plan": "测试方案",
        "test_result": "测试结果",
        "problem_solution": "问题与解决方案",
        "summary": "总结",
        "references": "参考文献",
        "appendix": "附录",
    }

    FIELD_ALIASES: Dict[str, List[str]] = {
        "purpose": ["实验目的", "课程设计目的", "设计目的", "目的"],
        "principle": ["实验原理", "理论基础", "相关技术"],
        "environment": ["实验环境", "运行环境"],
        "procedure": ["实验步骤", "开发步骤", "实现步骤"],
        "overview": ["题目概述", "项目概述", "课题概述"],
        "approach": ["解题思路", "设计思路", "总体思路"],
        "implementation": ["程序实现", "系统实现", "功能实现"],
        "key_code": ["关键代码片段", "关键代码", "核心代码"],
        "result": ["实验结果", "运行结果", "展示结果"],
        "analysis": ["结果分析", "测试分析"],
        "conclusion": ["实验总结", "课程设计总结", "心得体会"],
        "abstract": ["摘要", "内容摘要"],
        "keywords": ["关键词", "关键字"],
        "background": ["项目背景", "开发背景", "选题背景"],
        "requirement_analysis": ["需求分析", "功能需求", "非功能需求"],
        "feasibility_analysis": ["可行性分析"],
        "system_design": ["系统设计", "总体设计", "概要设计"],
        "architecture_design": ["系统架构设计", "架构设计", "技术架构"],
        "module_design": ["功能模块设计", "模块设计", "功能设计"],
        "database_design": ["数据库设计", "数据表设计", "数据存储设计"],
        "ui_design": ["界面设计", "页面设计", "交互设计", "UI设计"],
        "development_environment": ["开发环境", "开发工具", "技术栈"],
        "implementation_detail": ["详细实现", "主要功能实现", "实现过程"],
        "core_code": ["核心代码说明", "核心代码", "关键代码说明"],
        "test_plan": ["测试方案", "测试设计"],
        "test_result": ["测试结果", "系统测试", "功能测试"],
        "problem_solution": ["问题与解决方案", "遇到的问题", "问题分析"],
        "summary": ["总结", "课程设计总结", "个人总结"],
        "references": ["参考文献", "参考资料"],
        "appendix": ["附录"],
    }

    COVER_DEFAULTS: Dict[str, str] = {
        "school_title": "课程设计报告",
        "course_name": "",
        "submit_date": "",
        "grade": "",
        "experiment_name": "",
        "project_name": "",
        "app_name": "",
        "teacher": "",
        "student_name": "",
        "student_id": "",
        "class_name": "",
        "major_class": "",
        "experiment_type": "",
        "location": "",
        "experiment_date": "",
        "signature": "",
        "signature_date": "",
        "progress_1": "完成选题，明确系统目标、用户角色、功能范围和课程设计报告结构。",
        "progress_2": "完成需求分析、总体架构设计、功能模块划分和数据存储方案设计。",
        "progress_3": "完成核心功能编码，实现主要页面交互、业务流程和数据读写逻辑。",
        "progress_4": "完成系统测试、问题修复、运行结果整理和课程设计报告撰写。",
    }

    COVER_ALIASES: Dict[str, str] = {
        "课程名称": "course_name",
        "提交日期": "submit_date",
        "成绩评定": "grade",
        "实验项目名称": "experiment_name",
        "项目名称": "project_name",
        "应用名称": "app_name",
        "指导教师": "teacher",
        "学生姓名": "student_name",
        "姓名": "student_name",
        "学号": "student_id",
        "专业班级": "class_name",
        "班级": "class_name",
        "实验类型": "experiment_type",
        "实验地点": "location",
        "实验时间": "experiment_date",
        "学生签名": "signature",
        "签名日期": "signature_date",
    }

    def __init__(
        self,
        llm=None,
        output_dir: str = "D:/documents",
        rag: Optional[RAG] = None,
        template_path: Optional[str] = None,
        history=None,
        user_input: str = "",
    ):
        self.llm = llm
        self.output_dir = Path(output_dir)
        self.output_dir.mkdir(parents=True, exist_ok=True)
        self.rag = rag
        self.template_path = self._resolve_template_path(template_path)
        self.history = history
        self.user_input = user_input
        self.image_dir = Path(__file__).resolve().parent.parent / "image"

        if not self.template_path or not Path(self.template_path).exists():
            raise FileNotFoundError(f"docxtpl template does not exist: {template_path}")

    def _resolve_template_path(self, template_path: Optional[str]) -> Optional[str]:
        if not template_path:
            return None
        path = Path(template_path)
        candidates = [path]
        if not path.is_absolute():
            project_root = Path(__file__).resolve().parent.parent
            candidates.append(project_root / path)
            candidates.append(project_root.parent / path)
        for candidate in candidates:
            if candidate.exists():
                return str(candidate.resolve())
        return template_path

    def render(
        self,
        plan: DocumentPlan,
        filename: Optional[str] = None,
        fixed_values: Optional[Dict[str, str]] = None,
    ) -> str:
        safe_name = (
            "".join(c for c in plan.title if c.isalnum() or c in " _-.,").strip()
            or "output"
        )
        output_path = str(unique_path(self.output_dir / ensure_docx_filename(filename, safe_name)))

        tpl = DocxTemplate(self.template_path)
        context = self.build_context(plan=plan, tpl=tpl, fixed_values=fixed_values or {})
        template_vars = self._template_variables(tpl)
        tpl.render(context)
        tpl.save(output_path)
        self._postprocess_course_tables(output_path, plan, context)
        self._rewrite_plain_course_template(output_path, plan, context, has_template_vars=bool(template_vars))

        print(f"Document generated with docxtpl: {output_path}")
        return output_path

    def build_context(
        self,
        plan: DocumentPlan,
        tpl: DocxTemplate,
        fixed_values: Dict[str, str],
    ) -> Dict[str, object]:
        context: Dict[str, object] = {}
        context.update(self._build_cover_context(plan, fixed_values))
        context.update(self._build_declaration_context())
        context.update(self._build_body_context(plan))
        context.update(self._build_image_context(tpl))
        context.update(self._build_unknown_template_context(tpl, plan, context))
        return context

    def _build_cover_context(self, plan: DocumentPlan, fixed_values: Dict[str, str]) -> Dict[str, str]:
        defaults = dict(self.COVER_DEFAULTS)
        defaults["experiment_name"] = plan.title or ""
        defaults["project_name"] = plan.title or ""
        defaults["app_name"] = plan.title or ""
        defaults.update(fixed_values)

        for alias, key in self.COVER_ALIASES.items():
            if alias in fixed_values and key not in fixed_values:
                defaults[key] = fixed_values[alias]
            defaults.setdefault(alias, defaults.get(key, ""))
        return defaults

    def _build_declaration_context(self) -> Dict[str, str]:
        declaration = ""
        if self.rag and self.rag.has_index():
            declaration = self.rag.retrieve_text_if_contains(
                query="实验声明 诚信声明 独立完成声明 本人郑重声明",
                required_keywords=[
                    "实验声明",
                    "诚信声明",
                    "独立完成声明",
                    "诚信与独立完成声明",
                    "本人郑重声明",
                    "学生声明",
                ],
                top_k=6,
            )
        return {"experiment_declaration": declaration, "declaration": declaration}

    def _build_body_context(self, plan: DocumentPlan) -> Dict[str, object]:
        if self.llm:
            return self._build_body_context_with_llm(plan)

        context = {key: "" for key in self.BODY_FIELDS}
        grouped_sections = self._group_sections_by_field(plan)

        for key, field_title in self.BODY_FIELDS.items():
            contents = [
                self._generate_section_content(plan, section)
                for section in grouped_sections.get(key, [])
            ]
            contents = [content for content in contents if content]
            if not contents:
                standalone = self._generate_field_content_without_llm(plan, field_title)
                if standalone:
                    contents.append(standalone)
            context[key] = self._to_rich_text("\n\n".join(contents))
        return context

    def _build_body_context_with_llm(self, plan: DocumentPlan) -> Dict[str, object]:
        from langchain_core.messages import HumanMessage, SystemMessage

        context = {key: "" for key in self.BODY_FIELDS}
        plan_text = self._plan_sections_text(plan)
        rag_query = f"{plan.title}\n{plan_text}"
        rag_context = self.rag.reference_text(rag_query, top_k=6) if self.rag and self.rag.has_index() else ""
        field_lines = "\n".join(f'- "{key}": {title}' for key, title in self.BODY_FIELDS.items())

        system = """你是专业的课程设计和实验报告撰写助手。
请根据文档规划一次性生成模板字段内容。
要求：
- 只返回 JSON 对象，不要 markdown 代码块，不要解释。
- JSON key 必须完全使用给定英文字段名。
- value 使用可直接放入 Word 模板的中文正文。
- 不要输出字段标题本身，不要写“待补充”“请填写”等占位语。
- 移动应用开发课程设计要写清需求分析、系统设计、数据库/存储设计、界面设计、实现、测试和总结。
- 如果缺少真实代码或截图信息，可以写实现说明和测试说明，但不要编造不存在的具体文件名、账号、成绩或学号。"""
        user = f"""文档主题：{plan.title}
整体风格：{plan.overall_style}
目标读者：{plan.target_audience}

== 需要生成的字段 ==
{field_lines}

== 文档规划 ==
{plan_text}

== 用户上传文档参考 ==
{rag_context if rag_context else "无"}

请一次性生成完整 JSON。"""

        resp = self.llm.invoke([SystemMessage(content=system), HumanMessage(content=user)])

        try:
            values = json.loads(self._extract_json(resp.content.strip()))
        except json.JSONDecodeError:
            values = {}

        for key, title in self.BODY_FIELDS.items():
            value = str(values.get(key, "")).strip()
            if not value:
                value = self._generate_field_content_without_llm(plan, title)
            context[key] = self._to_rich_text(value)
        return context

    def _build_image_context(self, tpl: DocxTemplate) -> Dict[str, object]:
        context: Dict[str, object] = {}
        if not self.image_dir.exists():
            images: List[Path] = []
        else:
            images = sorted(
                f
                for f in self.image_dir.iterdir()
                if f.is_file() and f.suffix.lower() in (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp")
            )

        for idx in range(1, 17):
            image = images[idx - 1] if idx <= len(images) else None
            value = InlineImage(tpl, str(image), width=Mm(120)) if image else ""
            context[f"exp_image_{idx}"] = value
            context[f"image_{idx}"] = value
            context[f"screenshot_{idx}"] = value
        return context

    def _build_unknown_template_context(
        self,
        tpl: DocxTemplate,
        plan: DocumentPlan,
        context: Dict[str, object],
    ) -> Dict[str, object]:
        missing = self._template_variables(tpl) - set(context)
        generated: Dict[str, object] = {}
        for name in sorted(missing):
            body_key = self._match_body_field(name)
            if body_key and body_key in context:
                generated[name] = context[body_key]
                continue

            cover_key = self._match_cover_field(name)
            if cover_key:
                generated[name] = str(context.get(cover_key, ""))
                continue

            generated[name] = self._to_rich_text(self._generate_field_content(plan, name))
        return generated

    def _postprocess_course_tables(
        self,
        output_path: str,
        plan: DocumentPlan,
        context: Dict[str, object],
    ) -> None:
        """Fill common course-design template tables that do not use variables."""
        doc = Document(output_path)
        changed = False
        progress_items = [
            "完成选题，明确系统目标、用户角色、功能范围和课程设计报告结构。",
            "完成需求分析、总体架构设计、功能模块划分和数据存储方案设计。",
            "完成核心功能编码，实现主要页面交互、业务流程和数据读写逻辑。",
            "完成系统测试、问题修复、运行结果整理和课程设计报告撰写。",
        ]

        for table in doc.tables:
            progress_index = 0
            for row in table.rows:
                cells = row.cells
                if not cells:
                    continue
                label = self._cell_text(cells[0])

                if "目的" == label or label.endswith("目的"):
                    purpose = self._course_purpose_text(plan)
                    changed |= self._set_row_value(cells, purpose)
                    continue

                if "进度安排" in label and len(cells) >= 3:
                    if "工作内容" in self._cell_text(cells[-1]):
                        continue
                    if progress_index < len(progress_items):
                        changed |= self._set_cell_text(cells[-1], progress_items[progress_index])
                        progress_index += 1
                    continue

                if "主要参考资料" in label or "参考资料" in label:
                    references = str(context.get("references") or "").strip()
                    if not references or "[" not in references:
                        references = self._default_references(plan)
                    changed |= self._set_row_value(cells, references)

        if changed:
            doc.save(output_path)

    def _rewrite_plain_course_template(
        self,
        output_path: str,
        plan: DocumentPlan,
        context: Dict[str, object],
        has_template_vars: bool,
    ) -> None:
        """Rewrite ordinary teacher templates that contain examples but no variables."""
        doc = Document(output_path)
        full_text = "\n".join(p.text for p in doc.paragraphs)
        if has_template_vars and "示例如下" not in full_text and "你的题目" not in full_text:
            return
        if "示例如下" not in full_text and "你的题目" not in full_text and "书籍信息管理程序" not in full_text:
            return

        changed = False
        replacements = {
            "你的题目": plan.title,
            "你的学号": str(context.get("student_id") or ""),
            "你的姓名": str(context.get("student_name") or ""),
            "指导教师姓名": str(context.get("teacher") or ""),
        }
        for paragraph in doc.paragraphs:
            old = paragraph.text
            new = old
            for src, dst in replacements.items():
                if src in new:
                    new = new.replace(src, dst)
            if new != old:
                self._set_paragraph_text(paragraph, new)
                changed = True

        block_map = [
            ("1. 需求分析", "requirement_analysis"),
            ("2. 总体设计", "system_design"),
            ("2.1 主要数据结构", "database_design"),
            ("2.2 软件结构", "architecture_design"),
            ("3. 详细设计", "implementation_detail"),
            ("4. 程序界面", "ui_design"),
            ("5. 测试模块", "test_plan"),
            ("5.1 测试目的", "test_plan"),
            ("5.2 测试环境", "development_environment"),
            ("5.3 测试内容", "test_plan"),
            ("5.4 测试结果", "test_result"),
            ("6. 总结", "summary"),
            ("参考文献", "references"),
        ]

        sample_markers = ("示例如下", "书籍信息", "BookInfo", "Book.txt", "主界面略", "添加书籍信息界面略", "你的题目")
        while True:
            paragraphs = list(doc.paragraphs)
            found = []
            for idx, paragraph in enumerate(paragraphs):
                text = paragraph.text.strip()
                for marker, key in block_map:
                    if text == marker or text.startswith(marker + " "):
                        found.append((idx, marker, key))
                        break
            if not found:
                break

            changed_one = False
            found.sort(key=lambda item: item[0])
            for pos, (start, marker, key) in enumerate(found):
                end = found[pos + 1][0] if pos + 1 < len(found) else len(paragraphs)
                old_text = "\n".join(p.text for p in paragraphs[start + 1 : end])
                if old_text.strip() and not any(flag in old_text for flag in sample_markers):
                    continue
                content = self._plain_template_content_for(key, plan, context).strip()
                if not content:
                    continue
                self._replace_paragraph_block(doc, start, end, content)
                changed = True
                changed_one = True
                break
            if not changed_one:
                break

        if changed:
            doc.save(output_path)

    def _plain_template_content_for(
        self,
        key: str,
        plan: DocumentPlan,
        context: Dict[str, object],
    ) -> str:
        aliases_by_key = {
            "requirement_analysis": ["需求分析", "功能需求", "非功能需求"],
            "system_design": ["系统设计", "总体设计"],
            "database_design": ["数据存储设计", "数据库设计", "主要数据结构"],
            "architecture_design": ["系统架构设计", "软件结构", "架构设计", "模块设计"],
            "implementation_detail": ["详细实现", "详细设计", "核心代码说明", "程序实现"],
            "ui_design": ["界面设计", "程序界面", "页面设计"],
            "development_environment": ["开发环境", "测试环境"],
            "test_plan": ["测试方案", "测试模块", "测试目的", "测试内容"],
            "test_result": ["测试结果"],
            "summary": ["总结", "课程设计总结"],
            "references": ["参考文献", "参考资料"],
        }
        aliases = aliases_by_key.get(key, []) + self.FIELD_ALIASES.get(key, []) + [self.BODY_FIELDS.get(key, key)]
        parts = []
        for section in plan.sections:
            title = getattr(section, "title", "")
            if any(section_matches_placeholder(title, alias) for alias in aliases if alias):
                outline = getattr(section, "content_outline", "")
                points = getattr(section, "key_points", None) or []
                if outline:
                    parts.append(outline)
                if points:
                    parts.append("\n".join(f"{i + 1}. {point}" for i, point in enumerate(points)))
        if parts:
            return "\n\n".join(parts)

        value = str(context.get(key) or "").strip()
        if value and "待补充" not in value and "请填写" not in value:
            return value
        return self._generate_field_content_without_llm(plan, self.BODY_FIELDS.get(key, key))

    def _replace_paragraph_block(self, doc, start: int, end: int, content: str) -> None:
        paragraphs = list(doc.paragraphs)
        heading = paragraphs[start]
        old_body = paragraphs[start + 1 : end]
        anchor = heading
        for text in self._split_content_paragraphs(content):
            anchor = self._insert_paragraph_after(anchor, text, style_name=self._body_style_name(heading))
        for paragraph in old_body:
            self._delete_paragraph(paragraph)

    @staticmethod
    def _split_content_paragraphs(content: str) -> List[str]:
        parts = []
        for block in re.split(r"\n\s*\n+", content):
            block = block.strip()
            if not block:
                continue
            lines = [line.strip() for line in block.splitlines() if line.strip()]
            if len(lines) > 1 and all(re.match(r"^(\d+[\.\、]|[-*])\s*", line) for line in lines):
                parts.extend(lines)
            else:
                parts.append("\n".join(lines))
        return parts

    @staticmethod
    def _body_style_name(heading) -> Optional[str]:
        try:
            return heading.style.name if heading.style else None
        except Exception:
            return None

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

    def _course_purpose_text(self, plan: DocumentPlan) -> str:
        return (
            f"本课程设计围绕“{plan.title}”展开，目标是在理解移动应用开发流程的基础上，"
            "完成从需求分析、系统设计、界面设计、功能实现到测试验证的完整实践。"
            "通过该项目，训练对真实应用场景的抽象能力、模块化设计能力、数据存储与交互实现能力，"
            "并形成结构完整、内容可追溯的课程设计报告。"
        )

    @staticmethod
    def _default_references(plan: DocumentPlan) -> str:
        return (
            "[1] Android Developers. Android Developers Documentation[EB/OL].\n"
            "[2] 郭霖. 第一行代码 Android[M]. 北京: 人民邮电出版社.\n"
            f"[3] {plan.title}项目需求、源码与测试记录."
        )

    @staticmethod
    def _cell_text(cell) -> str:
        return cell.text.replace("\n", "").strip()

    @staticmethod
    def _set_cell_text(cell, text: str) -> bool:
        old = cell.text
        if old == text:
            return False
        cell.text = text
        return True

    def _set_row_value(self, cells, text: str) -> bool:
        changed = False
        seen = set()
        for cell in cells[1:] if len(cells) > 1 else cells:
            marker = id(cell._tc)
            if marker in seen:
                continue
            seen.add(marker)
            changed |= self._set_cell_text(cell, text)
        return changed

    def _group_sections_by_field(self, plan: DocumentPlan) -> Dict[str, List[object]]:
        section_map = self._section_map()
        grouped_sections: Dict[str, List[object]] = {}
        for section in plan.sections:
            key = match_section_key(section.title, section_map) or self._match_body_field(section.title)
            if key:
                grouped_sections.setdefault(key, []).append(section)
        return grouped_sections

    def _section_map(self) -> Dict[str, str]:
        mapping: Dict[str, str] = {}
        for key, title in self.BODY_FIELDS.items():
            mapping[title] = key
            for alias in self.FIELD_ALIASES.get(key, []):
                mapping[alias] = key
        return mapping

    def _match_body_field(self, text: str) -> Optional[str]:
        clean = str(text or "").strip()
        if clean in self.BODY_FIELDS:
            return clean
        for key, title in self.BODY_FIELDS.items():
            if section_matches_placeholder(title, clean):
                return key
            for alias in self.FIELD_ALIASES.get(key, []):
                if section_matches_placeholder(alias, clean):
                    return key
        return None

    def _match_cover_field(self, text: str) -> Optional[str]:
        clean = str(text or "").strip()
        if clean in self.COVER_DEFAULTS:
            return clean
        for alias, key in self.COVER_ALIASES.items():
            if section_matches_placeholder(alias, clean):
                return key
        return None

    @staticmethod
    def _template_variables(tpl: DocxTemplate) -> Set[str]:
        try:
            return set(tpl.get_undeclared_template_variables())
        except Exception:
            return set()

    def _generate_section_content(self, plan, section) -> str:
        if self.llm:
            return self._write_section_with_llm(plan, section)

        parts = []
        if getattr(section, "content_outline", None):
            parts.append(str(section.content_outline))
        key_points = getattr(section, "key_points", None) or []
        if key_points:
            parts.append("\n".join(f"{i + 1}. {p}" for i, p in enumerate(key_points)))
        return "\n".join(parts).strip()

    def _generate_field_content(self, plan, field_title: str) -> str:
        if self.llm:
            return self._write_field_with_llm(plan, field_title)
        return self._generate_field_content_without_llm(plan, field_title)

    def _generate_field_content_without_llm(self, plan, field_title: str) -> str:
        parts = []
        matched = []
        for section in plan.sections:
            if section_matches_placeholder(section.title, field_title):
                matched.append(section)
        source_sections = matched or plan.sections

        for section in source_sections:
            outline = getattr(section, "content_outline", "")
            key_points = getattr(section, "key_points", None) or []
            if outline:
                parts.append(f"{section.title}: {outline}")
            if key_points:
                parts.append("；".join(str(p) for p in key_points))
        return "\n".join(parts).strip()

    def _write_field_with_llm(self, plan, field_title: str) -> str:
        from langchain_core.messages import HumanMessage, SystemMessage
        from core.prompts import renderer_section_prompt

        system = renderer_section_prompt()
        user = f"""文档主题：{plan.title}
整体风格：{plan.overall_style}
目标读者：{plan.target_audience}

== 文档规划 ==
{self._plan_sections_text(plan)}

== 当前模板字段 ==
{field_title}

请根据文档规划，为该模板字段撰写可直接放入 Word 报告的正文内容。
不要输出字段标题本身，不要写“待补充”“请填写”等占位语。"""

        resp = self.llm.invoke([SystemMessage(content=system), HumanMessage(content=user)])
        return resp.content.strip()

    def _write_section_with_llm(self, plan, section) -> str:
        from langchain_core.messages import HumanMessage, SystemMessage
        from core.prompts import renderer_section_prompt

        search_context = ""
        if getattr(section, "needs_search", False) and getattr(section, "search_queries", None):
            search_context = self._search(section.search_queries)

        rag_context = ""
        if self.rag and self.rag.has_index():
            rag_context = self.rag.retrieve_text(section.title, top_k=3)

        kp_text = "\n".join(f"- {p}" for p in section.key_points) if getattr(section, "key_points", None) else "无"
        system = renderer_section_prompt()
        user = f"""文档主题：{plan.title}
整体风格：{plan.overall_style}
目标读者：{plan.target_audience}

== 当前章节 ==
标题：{section.title}
写作大纲：{section.content_outline}
关键要点：
{kp_text}

== 参考资料 ==
{search_context if search_context else "无"}

== 用户上传文档参考 ==
{rag_context if rag_context else "无"}

请写出该章节的完整正文内容。"""

        resp = self.llm.invoke([SystemMessage(content=system), HumanMessage(content=user)])
        return resp.content.strip()

    def _plan_sections_text(self, plan: DocumentPlan) -> str:
        lines = []
        for section in plan.sections:
            key_points = "；".join(getattr(section, "key_points", None) or [])
            line = f"- {section.title}: {section.content_outline}"
            if key_points:
                line += f"（要点：{key_points}）"
            lines.append(line)
        return "\n".join(lines)

    def _search(self, queries: Iterable[str]) -> str:
        try:
            from tools.web_search_tool import web_search
        except ImportError:
            return "(搜索工具不可用)"

        lines = []
        for q in list(queries)[:2]:
            try:
                results = web_search(q, num_results=5)
                if results:
                    lines.append(f"搜索: {q}")
                    for r in results[:3]:
                        lines.append(f"- {r.get('title', '')}: {r.get('snippet', '')}")
            except Exception as e:
                lines.append(f"搜索失败 [{q}]: {e}")
        return "\n".join(lines) if lines else "(无结果)"

    @staticmethod
    def _extract_json(text: str) -> str:
        text = text.strip()
        match = re.search(r"```(?:json)?\s*([\s\S]*?)```", text)
        if match:
            return match.group(1).strip()
        start = text.find("{")
        end = text.rfind("}")
        if start != -1 and end != -1 and end > start:
            return text[start : end + 1]
        return text

    @staticmethod
    def _to_rich_text(text: str) -> str:
        return text or ""
