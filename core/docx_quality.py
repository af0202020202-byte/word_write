import re
from pathlib import Path
from typing import Dict, List

from docx import Document


PLACEHOLDER_RE = re.compile(r"(\{\{.*?\}\}|\{%.*?%\})")


def validate_docx(path: str) -> Dict[str, object]:
    """Run lightweight structural checks on a generated DOCX."""
    doc_path = Path(path)
    if not doc_path.exists():
        raise FileNotFoundError(f"Generated document does not exist: {doc_path}")

    doc = Document(str(doc_path))
    paragraphs = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    table_texts: List[str] = []
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                text = cell.text.strip()
                if text:
                    table_texts.append(text)

    all_text = "\n".join(paragraphs + table_texts)
    placeholders = sorted(set(PLACEHOLDER_RE.findall(all_text)))
    empty_paragraph_count = sum(1 for p in doc.paragraphs if not p.text.strip())

    issues: List[str] = []
    if placeholders:
        issues.append(f"Unresolved template placeholders: {', '.join(placeholders[:10])}")
    if len(all_text) < 500:
        issues.append("Document text is unusually short; generation may be incomplete.")
    template_residue = [
        marker
        for marker in ("你的题目", "你的学号", "你的姓名", "指导教师姓名", "示例如下", "书籍信息管理程序", "BookInfo", "Book.txt")
        if marker in all_text
    ]
    if template_residue:
        issues.append(f"Template example text remains: {', '.join(template_residue[:8])}")

    return {
        "ok": not issues,
        "issues": issues,
        "unresolved_placeholders": placeholders,
        "paragraph_count": len(paragraphs),
        "table_count": len(doc.tables),
        "empty_paragraph_count": empty_paragraph_count,
        "character_count": len(all_text),
    }
