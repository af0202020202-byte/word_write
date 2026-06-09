import re
from pathlib import Path
from typing import Dict, Optional


def clean_match_text(text: str) -> str:
    """Normalize short Chinese titles/placeholders for fuzzy matching."""
    return re.sub(r"[、。，．\s\d.]", "", text or "")


def section_matches_placeholder(section_title: str, placeholder_name: str) -> bool:
    """检查章节标题是否与占位符名匹配（支持模糊匹配）。"""
    if placeholder_name in section_title or section_title in placeholder_name:
        return True

    clean_title = clean_match_text(section_title)
    clean_placeholder = clean_match_text(placeholder_name)
    if not clean_title or not clean_placeholder:
        return False

    if clean_placeholder in clean_title or clean_title in clean_placeholder:
        return True

    title_words = set(clean_title)
    placeholder_words = set(clean_placeholder)
    if len(placeholder_words) > 1 and len(title_words) > 1:
        overlap = title_words & placeholder_words
        return len(overlap) >= min(len(title_words), len(placeholder_words)) * 0.5

    return False


def match_section_key(section_title: str, section_map: Dict[str, str]) -> Optional[str]:
    """Return template context key matched by a section title."""
    if section_title in section_map:
        return section_map[section_title]

    for title, key in section_map.items():
        if section_matches_placeholder(section_title, title):
            return key
    return None


def ensure_docx_filename(filename: str | None, fallback_stem: str = "output") -> str:
    """Return a Word filename, appending .docx when the user omitted a suffix."""
    name = (filename or "").strip()
    if not name:
        name = f"{fallback_stem}.docx"
    path = Path(name)
    if not path.suffix:
        name = f"{name}.docx"
    return name


def unique_path(path: str | Path) -> Path:
    """Return a non-existing path by appending _1, _2, ... when needed."""
    candidate = Path(path)
    if not candidate.exists():
        return candidate

    counter = 1
    while True:
        next_path = candidate.with_name(f"{candidate.stem}_{counter}{candidate.suffix}")
        if not next_path.exists():
            return next_path
        counter += 1
