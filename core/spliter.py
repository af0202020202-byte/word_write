"""文档分割器：将上传的文件按章节拆分为 标题→内容 结构"""
import re
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import List

from docx import Document as DocxDocument

from core.models import SectionData, ParagraphData


class Spliter:
    """文档分割器"""

    @staticmethod
    def split(file_path: str) -> List[SectionData]:
        """按章节拆分文档，返回标题→内容 配对列表"""
        path = Path(file_path)
        if not path.exists():
            raise FileNotFoundError(f"文件不存在: {path}")

        ext = path.suffix.lower()
        if ext == ".docx":
            return Spliter._split_docx(path)
        elif ext == ".doc":
            return Spliter._split_doc(path)
        elif ext in (".txt", ".md"):
            return Spliter._split_text(path)
        else:
            raise ValueError(f"不支持的文件格式: {ext}（支持 .doc .docx .txt .md）")

    # ── Word 文档 ──────────────────────────────────────────

    @staticmethod
    def _split_docx(path: Path) -> List[SectionData]:
        doc = DocxDocument(str(path))
        sections: List[SectionData] = []
        current: SectionData | None = None

        HEADING_KEYWORDS = ("heading", "标题", "заголовок")

        for para in doc.paragraphs:
            text = para.text.strip()
            if not text:
                continue

            style = para.style
            style_name = para.style.name
            
            has_image = "graphic" in para._element.xml  # 检测段落中是否包含图片

            # 更健壮的标题检测：样式名 / style_id / 内置样式
            style_lower = style.name.lower()
            is_heading = (
                style_lower.startswith(HEADING_KEYWORDS)
                or (style.style_id and style.style_id.lower().startswith("heading"))
                or (style.builtin and "heading" in style_lower)
            )

            if is_heading:
                level = 1
                for kw in HEADING_KEYWORDS:
                    after = style_lower.replace(kw, "").strip()
                    if after.isdigit():
                        level = int(after)
                        break
                if current:
                    sections.append(current)

                current = SectionData(
                    title=text,
                    level=level,
                    style=style.name,
                    section_type="heading",
                    has_image=has_image,
                    document_type="word",
                    paragraphs=[]
                    )
                
            else:
                if current is None:
                    current = SectionData(
                        title=path.stem,
                        level=1,
                        style="Normal",
                        section_type="document",
                        has_image=False,
                        document_type="word",
                        paragraphs=[]
                    )
                paragraph_data = ParagraphData(
                    text=text,
                    style=style.name,
                    has_image=has_image,
                    section_type="paragraph"
                )
                
                current.paragraphs.append(paragraph_data)

                if has_image:
                    current.has_image = True

        if current:
            sections.append(current)

        return sections

    # ── 旧版 .doc ─────────────────────────────────────────

    @staticmethod
    def _split_doc(path: Path) -> List[SectionData]:
        converted = Spliter._try_convert_doc_to_docx(path)
        if converted:
            try:
                return Spliter._split_docx(converted)
            finally:
                shutil.rmtree(converted.parent, ignore_errors=True)
        plain_sections = Spliter._try_split_plain_text_doc(path)
        if plain_sections is not None:
            return plain_sections
        """用 antiword 提取 .doc 文本，再按标题拆分"""
        try:
            result = subprocess.run(
                ["antiword", "-m", "UTF-8", str(path)],
                capture_output=True, timeout=30
            )
            raw = result.stdout.decode("utf-8", errors="replace")
        except Exception as e:
            # antiword 不可用时回退到 olefile 提取原始文本
            try:
                import olefile
                ole = olefile.OleFileIO(str(path))
                stream = ole.openstream("WordDocument")
                raw = stream.read().decode("utf-8", errors="replace")
                ole.close()
            except Exception:
                raise RuntimeError(
                    "无法读取 .doc 文件：未找到 antiword，olefile 不可用，并且未能通过 "
                    "Microsoft Word 或 LibreOffice 转换为 .docx。请安装 LibreOffice/Word，"
                    "或先手动另存为 .docx 后上传。"
                ) from e

        lines = raw.split("\n")
        sections: List[SectionData] = []
        current: SectionData | None = None

        for line in lines:
            stripped = line.strip()
            if not stripped:
                continue

            heading = Spliter._match_heading(stripped)
            if heading:
                if current:
                    sections.append(current)
                current = SectionData(
                    title=heading["title"],
                    level=heading["level"],
                    style="heading",
                    section_type="heading",
                    document_type="doc",
                    paragraphs=[]
                    )
            else:
                if current is None:
                    current = SectionData(
                        title=path.stem,
                        level=1,
                        style="Normal",
                        section_type="document",
                        document_type="doc",
                        paragraphs=[]
                    )
                paragraph_data = ParagraphData(
                    text=stripped,
                    style="Normal",
                    section_type="paragraph"
                )
                current.paragraphs.append(paragraph_data)

        if current:
            sections.append(current)

        return sections

    # ── 纯文本 / Markdown ─────────────────────────────────

    @staticmethod
    def _try_split_plain_text_doc(path: Path) -> List[SectionData] | None:
        data = path.read_bytes()
        if not data or b"\x00" in data[:512]:
            return None

        raw = None
        for encoding in ("utf-8-sig", "utf-8", "gb18030"):
            try:
                raw = data.decode(encoding)
                break
            except UnicodeDecodeError:
                continue
        if raw is None:
            return None
        if not any(marker in raw[:2000] for marker in ("\n", "#", "<html", "<body")):
            return None
        return Spliter._split_raw_text(raw, path)

    @staticmethod
    def _try_convert_doc_to_docx(path: Path) -> Path | None:
        tmp_dir = Path(tempfile.mkdtemp(prefix="word_agent_doc_"))
        target = tmp_dir / f"{path.stem}.docx"

        try:
            import win32com.client  # type: ignore

            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            doc = word.Documents.Open(str(path.resolve()))
            doc.SaveAs(str(target.resolve()), FileFormat=16)
            doc.Close(False)
            word.Quit()
            if target.exists():
                return target
        except Exception:
            pass

        for exe in ("soffice", "libreoffice"):
            try:
                result = subprocess.run(
                    [
                        exe,
                        "--headless",
                        "--convert-to",
                        "docx",
                        "--outdir",
                        str(tmp_dir),
                        str(path),
                    ],
                    capture_output=True,
                    text=True,
                    timeout=60,
                )
                converted = tmp_dir / f"{path.stem}.docx"
                if result.returncode == 0 and converted.exists():
                    if converted != target:
                        shutil.move(str(converted), str(target))
                    return target
            except Exception:
                pass

        shutil.rmtree(tmp_dir, ignore_errors=True)
        return None

    @staticmethod
    def _split_text(path: Path) -> List[SectionData]:
        raw = path.read_text(encoding="utf-8")
        return Spliter._split_raw_text(raw, path)

    @staticmethod
    def _split_raw_text(raw: str, path: Path) -> List[SectionData]:
        lines = raw.split("\n")

        sections: List[SectionData] = []
        current: SectionData | None = None

        for line in lines:
            stripped = line.strip()
            if not stripped:
                continue

            heading = Spliter._match_heading(stripped)
            if heading:
                if current:
                    sections.append(current)

                current = SectionData(
                    title=heading["title"],
                    level=heading["level"],
                    style="heading",
                    section_type="heading",
                    document_type="text",
                    paragraphs=[]
                    )
            
            else:
                if current is None:
                    current = SectionData(
                        title=path.stem,
                        level=1,
                        style="Normal",
                        section_type="document",
                        document_type=path.suffix.lower(),
                        paragraphs=[]
                    )

                paragraph_data = ParagraphData(
                    text=stripped,
                    style="Normal",
                    section_type="paragraph"
                )
                current.paragraphs.append(paragraph_data)

        if current:
            sections.append(current)
        return Spliter._chunk_large_sections(sections, path)

    @staticmethod
    def _chunk_large_sections(
        sections: List[SectionData],
        path: Path,
        max_chars: int = 8000,
        max_lines: int = 180,
    ) -> List[SectionData]:
        chunked: List[SectionData] = []
        for section in sections:
            paragraphs = section.paragraphs
            total_chars = sum(len(p.text) for p in paragraphs)
            if total_chars <= max_chars and len(paragraphs) <= max_lines:
                chunked.append(section)
                continue

            current: List[ParagraphData] = []
            current_chars = 0
            chunk_no = 1

            def flush():
                nonlocal current, current_chars, chunk_no
                if not current:
                    return
                chunked.append(
                    SectionData(
                        title=f"{section.title} 片段{chunk_no}",
                        paragraphs=current,
                        level=section.level,
                        style=section.style,
                        section_type=section.section_type,
                        has_image=section.has_image,
                        template_name=section.template_name,
                        document_type=section.document_type or path.suffix.lower(),
                    )
                )
                current = []
                current_chars = 0
                chunk_no += 1

            for para in paragraphs:
                para_len = len(para.text)
                if current and (current_chars + para_len > max_chars or len(current) >= max_lines):
                    flush()
                current.append(para)
                current_chars += para_len
            flush()

        return chunked

    @staticmethod
    def _match_heading(line: str) -> dict | None:
        """检测一行是否为标题，返回 {title, level} 或 None"""
        # Markdown: # ~ ######
        m = re.match(r"^(#{1,6})\s+(.+)$", line)
        if m:
            return {"title": m.group(2), "level": len(m.group(1))}
        # 中文数字标题: "一、", "（一）", "1、", "(1)"
        m = re.match(r"^([（(]?\d+[）)]?|[一二三四五六七八九十]+)[、.．]\s*(.+)$", line)
        if m:
            return {"title": f"{m.group(1)} {m.group(2)}", "level": 1 if re.match(r'^[一二三四五六七八九十]+$', m.group(1)) else 2}
        # 纯数字+点: "1. ", "2.1 "，标题至少 2 个中文字符
        m = re.match(r"^(\d+(?:\.\d+)*)\s+(.{2,})$", line)
        if m:
            return {"title": f"{m.group(1)} {m.group(2)}", "level": m.group(1).count(".") + 1}
        return None

    @staticmethod
    def preview(sections: List[SectionData], max_chars: int = 80) -> str:
        """生成可读预览"""
        lines = [f"共 {len(sections)} 个章节\n"]
        for i, sec in enumerate(sections, 1):
            all_text = " ".join(p.text for p in sec.paragraphs)
            preview_text = all_text[:max_chars]
            lines.append(f"  {i}. [{'>' * sec.level}] {sec.title}")
            lines.append(f"     样式：{sec.style}")
            lines.append(f"     段落数：{len(sec.paragraphs)}")
            lines.append(f"     内容: {preview_text}{'...' if len(all_text) > max_chars else ''}")
        return "\n".join(lines)
