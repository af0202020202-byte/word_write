import re
import shutil
from pathlib import Path
from typing import Dict, List, Optional

from langchain_core.messages import HumanMessage, SystemMessage
from langchain_openai import ChatOpenAI
from docx import Document
from docx.shared import Inches, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docxtpl import DocxTemplate,InlineImage

from core.models import DocumentPlan, Section, ParagraphData
from core.prompts import renderer_section_prompt, renderer_placeholder_prompt
from core.rag import RAG
from core.render_utils import ensure_docx_filename, section_matches_placeholder, unique_path

_PLACEHOLDER_RE = re.compile(r"\{\{(.+?)\}\}")

class DocxTemplateBuilder:
    """基于 docxtpl 的模板构建器，支持占位符替换和图片插入"""

    def __init__(self, template_path: str, output_path: str):
        if not template_path or not Path(template_path).exists():
            raise FileNotFoundError(f"模板不存在: {template_path}")
        self.template_path = template_path
        self.output_path = output_path
        self.tpl = DocxTemplate(template_path)
    def build_context(
        self,
        meta_values: Optional[Dict[str, str]] = None,
        content_values: Optional[Dict[str, str]] = None,
    ) -> Dict[str, str]:
        context = {}
        if meta_values:
            context.update(meta_values)
        if content_values:
            context.update(content_values)
        return context
    def add_inline_image(self, field_name: str, image_path: str, width_mm: float = 80):
        """返回可以塞进 context 的图片对象"""
        if not Path(image_path).exists():
            return None
        return InlineImage(self.tpl, image_path, width=Mm(width_mm))
    def render(self, context: Dict[str, object]) -> str:
        self.tpl.render(context)
        self.tpl.save(self.output_path)
        return self.output_path

class DocumentBuilder:
    """Word 文档构建器，基于模板（template.docx）创建文档，使用模板样式而非硬编码格式"""

    def __init__(self, path: str, template_path: Optional[str] = None, keep_body: bool = False):
        self.path = path
        self._keep_body = keep_body
        if template_path and Path(template_path).exists():
            shutil.copy(template_path, path)
            self.doc = Document(path)
            self._using_template = True
            if not keep_body:
                self._clear_body()
        else:
            self.doc = Document()
            self._using_template = False
        self._ast = self._extract_ast()

    def _extract_ast(self) -> list:
        """提取模板的 AST（段落样式结构），供 Renderer 参考"""
        ast = []
        for p in self._iter_all_paragraphs():
            if not p.text.strip():
                continue
            ast.append({
                "style": p.style.name if p.style else "Normal",
                "length": len(p.text),
                "alignment": str(p.alignment),
            })
        return ast

    def _clear_body(self):
        """清除模板正文段落，仅保留样式和节属性"""
        body = self.doc.element.body
        ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        paras = body.findall(f'{{{ns}}}p')
        for p in paras:
            body.remove(p)

    # ── 占位符相关方法 ───────────────────────────────────────

    def extract_placeholders(self) -> Dict[str, str]:
        """扫描文档中所有 {{占位符}}，返回 {占位符名: 所在段落文本}"""
        result: Dict[str, str] = {}
        for p in self._iter_all_paragraphs():
            found = _PLACEHOLDER_RE.findall(p.text)
            for name in found:
                key = f"{{{{{name}}}}}"
                if key not in result:
                    result[key] = p.text.strip()
        return result

    def has_placeholders(self) -> bool:
        """检查模板是否包含占位符"""
        for p in self._iter_all_paragraphs():
            if _PLACEHOLDER_RE.search(p.text):
                return True
        return False

    def fill_placeholders(self, values: Dict[str, str]):
        """遍历所有段落，将 {{占位符}} 替换为对应值"""
        for p in self.doc.paragraphs:
            for key, val in values.items():
                placeholder = f"{{{{{key}}}}}"
                if placeholder in p.text:
                    # 替换段落中所有 run 的文本
                    for run in p.runs:
                        if placeholder in run.text:
                            run.text = run.text.replace(placeholder, val)
                    # 如果占位符跨多个 run，合并处理
                    full = p.text
                    if placeholder in full:
                        self._replace_in_paragraph(p, placeholder, val)

    @staticmethod
    def _replace_in_paragraph(para, old: str, new: str):
        """在段落级别替换文本（处理跨 run 的占位符）"""
        full_text = para.text
        if old not in full_text:
            return
        # 清除所有 run 的文本
        for run in para.runs:
            run.text = ""
        # 在第一个 run 中写入替换后的文本
        replaced = full_text.replace(old, new)
        if para.runs:
            para.runs[0].text = replaced
        else:
            para.add_run(replaced)

    def _iter_all_paragraphs(self):
        for paragraph in self.doc.paragraphs:
            yield paragraph
        for table in self.doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        yield paragraph

    def get_ast_text(self) -> str:
        """返回 AST 文本摘要，供 prompt 使用"""
        if not self._ast:
            return "（无模板）"
        lines = ["模板结构预览（AST）："]
        for i, node in enumerate(self._ast[:20]):
            lines.append(
                f"[{i}] style={node['style']}"
                f"len={node['length']}"
                f"align={node['alignment']}"
            )
        return "\n".join(lines)

    def add_title(self, title: str, level: int = 1):
        """使用模板样式添加标题"""
        heading = self.doc.add_paragraph(title, style=f"Heading {level}")
        if level == 1:
            heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
        return heading

    def add_paragraph(self, para: ParagraphData):
        """使用 Normal 样式添加段落，强制写入 pStyle 引用"""
        p = self.doc.add_paragraph(para.text,style=para.style)
        # python-docx 默认不为 Normal 样式写 pStyle 元素，
        # 手动确保样式引用写入 XML，使 Word 正确继承样式定义
        pPr = p._element.find(qn("w:pPr"))
        if pPr is not None:
            pStyle = pPr.find(qn("w:pStyle"))
            if pStyle is None:
                pStyle = OxmlElement("w:pStyle")
                pStyle.set(qn("w:val"), p.style.style_id)
                pPr.insert(0, pStyle)
        return p

    def add_page_break(self):
        self.doc.add_page_break()

    def add_image(self, image_path: str, width: Optional[float] = None):
        kwargs = {}
        if width is not None:
            kwargs["width"] = Inches(width)
        self.doc.add_picture(str(image_path), **kwargs)

    def save(self):
        self.doc.save(self.path)


class Renderer:
    """文档渲染器：根据 DocumentPlan 生成 Word 文档"""

    def __init__(self, llm: ChatOpenAI, output_dir: str = "D:/documents", history=None,
                 rag: Optional[RAG] = None, template_path: Optional[str] = None,
                 user_input: str = "",use_docxtpl: bool = False):
        self.llm = llm
        self.output_dir = Path(output_dir)
        self.output_dir.mkdir(parents=True, exist_ok=True)
        self.history = history
        self.rag = rag
        self._session_id = ""
        self._template_path = template_path or self._default_template()
        self._image_dir = Path(__file__).resolve().parent.parent / "image"
        self._user_input = user_input
        self.use_docxtpl = use_docxtpl


    @staticmethod
    def _default_template() -> Optional[str]:
        """项目根目录下的 template.docx 作为默认模板"""
        tp = Path(__file__).resolve().parent.parent / "template.docx"
        return str(tp) if tp.exists() else None

    def render(self, plan: DocumentPlan, filename: Optional[str] = None,
               session_id: str = "", user_input: str = "") -> str:
        """执行 DocumentPlan，生成 Word 文档"""
        safe_name = (
            "".join(c for c in plan.title if c.isalnum() or c in " _-.,").strip()
            or "output"
        )
        doc_path = str(unique_path(self.output_dir / ensure_docx_filename(filename, safe_name)))
        self._session_id = session_id or self._session_id
        self._user_input = user_input or self._user_input

        # 检查模板是否包含占位符 → 使用占位符渲染模式
        probe = DocumentBuilder(doc_path, template_path=self._template_path, keep_body=True)
        if probe.has_placeholders():
            return self._render_with_template(plan, doc_path)

        # ── 原有流程：从空白模板构建 ──
        builder = DocumentBuilder(doc_path, template_path=self._template_path)
        total = len(plan.sections)
        ast_text = builder.get_ast_text()

        for idx, section in enumerate(plan.sections):
            print(f"[{idx+1}/{total}] {section.title}")

            search_context = ""
            if section.needs_search and section.search_queries:
                search_context = self._search(section.search_queries)

            rag_context = ""
            if self.rag and self.rag.has_index():
                rag_context = self.rag.retrieve_text(section.title, top_k=3)

            paragraphs = self._write_section(plan, section, search_context, rag_context, ast_text)

            builder.add_title(section.title, section.level)
            for p in paragraphs:
                builder.add_paragraph(p)

            if section.image_count > 0:
                self._try_insert_image(builder, section, section.image_count)

            if section.level == 1 and idx < total - 1:
                builder.add_page_break()

        builder.save()
        print(f"\n文档已生成: {doc_path}")
        return doc_path

    # ── 占位符模板渲染 ──────────────────────────────────────

    def _render_with_template(self, plan: DocumentPlan, doc_path: str) -> str:
        """使用含占位符的模板生成文档：保留模板结构，填充占位符"""
        builder = DocumentBuilder(doc_path, template_path=self._template_path, keep_body=True)
        placeholders = builder.extract_placeholders()

        print(f"检测到模板占位符模式，共 {len(placeholders)} 个占位符")
        for ph, ctx in placeholders.items():
            print(f"  {ph}  ←  {ctx[:60]}")

        # 1. 区分元数据占位符与内容占位符
        META_KEYS = {
            "课程名称", "提交日期", "成绩评定", "实验项目名称", "指导教师",
            "学生姓名", "学号", "专业班级", "实验类型", "实验地点",
            "实验时间", "学生签名", "签名日期",
        }

        meta_placeholders = {k: v for k, v in placeholders.items()
                             if k.strip("{}") in META_KEYS}
        content_placeholders = {k: v for k, v in placeholders.items()
                                if k.strip("{}") not in META_KEYS}

        # 2. LLM 填充元数据（从用户需求 + 规划中提取）
        meta_values = self._fill_meta(plan, meta_placeholders)

        # 3. LLM 逐章节生成内容，与内容占位符匹配
        content_values = self._fill_content(plan, content_placeholders)

        # 4. 合并并替换所有占位符
        all_values = {**meta_values, **content_values}
        all_values_clean = {k.strip("{}"): v for k, v in all_values.items()}
        builder.fill_placeholders(all_values_clean)

        builder.save()
        print(f"\n文档已生成（模板模式）: {doc_path}")
        return doc_path

    def _fill_meta(self, plan: DocumentPlan, placeholders: Dict[str, str]) -> Dict[str, str]:
        """LLM 从用户需求和规划中提取元数据字段值"""
        if not placeholders:
            return {}

        ph_list = "\n".join(f"  - {k}" for k in placeholders)
        system = renderer_placeholder_prompt()
        user = f"""用户原始需求：
{self._user_input}

文档规划摘要：
{plan.summary()}

请从以上信息中提取以下字段的值（如果无法从输入中确定，用合理的默认值或留空""）：
{ph_list}

请以 JSON 格式返回，key 为占位符名（不含花括号），value 为对应的填充值。"""

        resp = self.llm.invoke([
            SystemMessage(content=system),
            HumanMessage(content=user),
        ])
        raw = resp.content.strip()
        raw = self._extract_json(raw)

        try:
            import json
            return json.loads(raw)
        except json.JSONDecodeError:
            print(f"  警告：LLM 返回的元数据 JSON 解析失败，使用原始值")
            return {k.strip("{}"): "" for k in placeholders}

    def _fill_content(self, plan: DocumentPlan, placeholders: Dict[str, str]) -> Dict[str, str]:
        """为每个内容占位符生成 LLM 内容，与 plan.sections 匹配"""
        if not placeholders:
            return {}

        values: Dict[str, str] = {}

        # 构建 section 名称 → 占位符的映射
        ph_names = list(placeholders.keys())
        section_map = {s.title: s for s in plan.sections}

        for ph_full in ph_names:
            ph_name = ph_full.strip("{}")

            # 尝试匹配 plan 中的 section
            matched_section = None
            for sec_title, sec in section_map.items():
                # 模糊匹配：占位符名包含章节标题的关键词
                if section_matches_placeholder(sec_title, ph_name):
                    matched_section = sec
                    break

            if matched_section:
                search_context = ""
                if matched_section.needs_search and matched_section.search_queries:
                    search_context = self._search(matched_section.search_queries)

                rag_context = ""
                if self.rag and self.rag.has_index():
                    rag_context = self.rag.retrieve_text(matched_section.title, top_k=3)

                paragraphs = self._write_section(plan, matched_section, search_context, rag_context)
                content = "\n\n".join(p.text for p in paragraphs)
                values[ph_name] = content
                print(f"  ✓ {ph_name} ← 章节 [{matched_section.title}] 生成 {len(paragraphs)} 段")
            else:
                # 没有匹配的 section，让 LLM 根据占位符名生成
                content = self._write_standalone(plan, ph_name)
                values[ph_name] = content
                print(f"  ✓ {ph_name} ← 独立生成")

        return values

    def _write_standalone(self, plan: DocumentPlan, placeholder_name: str) -> str:
        """为无匹配 section 的占位符独立生成内容"""
        system = renderer_section_prompt()
        user = f"""文档主题：{plan.title}
整体风格：{plan.overall_style}
目标读者：{plan.target_audience}

请为以下章节撰写正文内容：
章节名：{placeholder_name}

请写出该章节的完整正文内容。"""

        resp = self.llm.invoke([
            SystemMessage(content=system),
            HumanMessage(content=user),
        ])
        raw = resp.content.strip()
        paragraphs = re.split(r"\n\n+|\n---\n", raw)
        return "\n\n".join(p.strip() for p in paragraphs if p.strip())

    @staticmethod
    def _extract_json(text: str) -> str:
        """从文本中提取 JSON（去除可能的 markdown 代码块标记）"""
        text = text.strip()
        match = re.search(r"```(?:json)?\s*([\s\S]*?)```", text)
        if match:
            return match.group(1).strip()
        # 尝试找到第一个 { 到最后一个 }
        start = text.find("{")
        end = text.rfind("}")
        if start != -1 and end != -1 and end > start:
            return text[start:end + 1]
        return text

    def _write_section(
        self, plan: DocumentPlan, section: Section, search_context: str, rag_context: str = "",
        ast_text: str = "",
    ) -> List[ParagraphData]:
        """LLM 生成某章节的全部段落文本"""
        system = renderer_section_prompt()

        kp_text = (
            "\n".join(f"- {p}" for p in section.key_points)
            if section.key_points
            else "(无)"
        )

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

        resp = self.llm.invoke([
            SystemMessage(content=system),
            HumanMessage(content=user),
        ])

        raw = resp.content.strip()
        # 用连续空行或 --- 分隔段落
        paragraphs = re.split(r"\n\n+|\n---\n", raw)
        paragraphs = [p.strip() for p in paragraphs if p.strip()]

        result = [ParagraphData(text=p, style="Normal") for p in paragraphs]

        if self.history:
            self.history.add_tool_call(
                session_id=self._session_id,
                tool_name="llm_write_section",
                tool_args={"section": section.title, "prompt_len": len(user)},
                result=f"生成 {len(result)} 段",
            )
        return result

    def _search(self, queries: List[str]) -> str:
        """执行 web search 返回文本摘要"""
        try:
            from tools.web_search_tool import web_search
        except ImportError:
            return "(搜索工具不可用)"

        lines = []
        for q in queries[:2]:
            try:
                results = web_search(q, num_results=5)
                if results:
                    lines.append(f"搜索: {q}")
                    for r in results[:3]:
                        lines.append(f"- {r.get('title','')}: {r.get('snippet','')}")
            except Exception as e:
                lines.append(f"搜索失败 [{q}]: {e}")
        result_text = "\n".join(lines) if lines else "(无结果)"

        if self.history:
            self.history.add_tool_call(
                session_id=self._session_id,
                tool_name="web_search",
                tool_args={"queries": queries[:2]},
                result=f"搜索到 {len(lines)} 条信息",
            )
        return result_text

    def _try_insert_image(self, builder: DocumentBuilder, section: Section, count: int = 1):
        """从 image/ 目录插入指定数量的图片到当前章节"""
        if not self._image_dir.exists():
            return
        images = sorted(
            f
            for f in self._image_dir.iterdir()
            if f.suffix.lower() in (".png", ".jpg", ".jpeg", ".gif")
        )
        if not images:
            return
        selected = images[:count]
        for img in selected:
            builder.add_image(str(img), width=5.5)
        names = ", ".join(i.name for i in selected)
        print(f"  → 插入 {len(selected)} 张图片: {names}")
