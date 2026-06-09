import shutil
import sqlite3
import subprocess
import uuid
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional

from core.template_normalizer import CourseTemplateNormalizer


class TemplateStore:
    """Store Word templates in SQLite and keep normalized .docx files."""

    SUPPORTED_EXT = {".docx", ".doc"}

    def __init__(self, project_root: Optional[str] = None, db_path: Optional[str] = None):
        self.project_root = Path(project_root) if project_root else Path(__file__).resolve().parent.parent
        self.template_dir = self.project_root / "data" / "templates"
        self.template_dir.mkdir(parents=True, exist_ok=True)
        self.db_path = Path(db_path) if db_path else self.project_root / "data" / "templates.db"
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.conn = sqlite3.connect(str(self.db_path), check_same_thread=False)
        self.conn.row_factory = sqlite3.Row
        self._init_db()
        self.bootstrap_default_template()

    def _init_db(self):
        self.conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS templates (
                id          TEXT PRIMARY KEY,
                name        TEXT NOT NULL UNIQUE,
                description TEXT DEFAULT '',
                file_path   TEXT NOT NULL,
                is_default  INTEGER NOT NULL DEFAULT 0,
                created_at  TEXT NOT NULL,
                updated_at  TEXT NOT NULL
            );

            CREATE INDEX IF NOT EXISTS idx_templates_default ON templates(is_default);
            """
        )
        self.conn.commit()

    def bootstrap_default_template(self):
        default_path = self.project_root / "template.docx"
        if default_path.exists() and not self.get_by_name("default"):
            self.add_template(
                name="default",
                source_path=str(default_path),
                description="Project default template",
                is_default=not self.get_default(),
            )

    def add_template(
        self,
        name: str,
        source_path: str,
        description: str = "",
        is_default: bool = False,
    ) -> Dict:
        source = self._resolve_existing_path(source_path)
        if not source.exists():
            raise FileNotFoundError(f"Template file does not exist: {source}")
        if source.suffix.lower() not in self.SUPPORTED_EXT:
            raise ValueError("Only .docx and .doc templates are supported")

        clean_name = name.strip() or source.stem
        template_id = uuid.uuid4().hex
        prepared_source = self._prepare_source(source, template_id)
        normalized_source = self._normalize_source_if_needed(prepared_source, template_id)
        target = self.template_dir / f"{template_id}.docx"
        shutil.copyfile(normalized_source, target)
        normalized = normalized_source != prepared_source
        if normalized and "normalized" not in description.lower():
            description = (description + " " if description else "") + "normalized course-design placeholders"

        now = datetime.now().isoformat(timespec="seconds")
        with self.conn:
            if is_default:
                self.conn.execute("UPDATE templates SET is_default = 0")
            self.conn.execute(
                """
                INSERT INTO templates
                (id, name, description, file_path, is_default, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (template_id, clean_name, description, str(target.resolve()), 1 if is_default else 0, now, now),
            )
        if not self.get_default():
            self.set_default(template_id)
        return self.get(template_id)

    def normalize_and_add_template(
        self,
        name: str,
        source_path: str,
        description: str = "",
        is_default: bool = False,
    ) -> Dict:
        return self.add_template(
            name=name,
            source_path=source_path,
            description=description,
            is_default=is_default,
        )

    def list_templates(self) -> List[Dict]:
        cur = self.conn.execute(
            "SELECT * FROM templates ORDER BY is_default DESC, created_at ASC"
        )
        return [self._row_to_dict(row) for row in cur.fetchall()]

    def get(self, template_id: str) -> Optional[Dict]:
        cur = self.conn.execute("SELECT * FROM templates WHERE id = ?", (template_id,))
        row = cur.fetchone()
        return self._row_to_dict(row) if row else None

    def get_by_name(self, name: str) -> Optional[Dict]:
        cur = self.conn.execute("SELECT * FROM templates WHERE name = ?", (name,))
        row = cur.fetchone()
        return self._row_to_dict(row) if row else None

    def get_default(self) -> Optional[Dict]:
        cur = self.conn.execute(
            "SELECT * FROM templates WHERE is_default = 1 ORDER BY updated_at DESC LIMIT 1"
        )
        row = cur.fetchone()
        return self._row_to_dict(row) if row else None

    def set_default(self, template_id: str) -> Dict:
        template = self.get(template_id)
        if not template:
            raise KeyError(f"Template not found: {template_id}")
        now = datetime.now().isoformat(timespec="seconds")
        with self.conn:
            self.conn.execute("UPDATE templates SET is_default = 0")
            self.conn.execute(
                "UPDATE templates SET is_default = 1, updated_at = ? WHERE id = ?",
                (now, template_id),
            )
        return self.get(template_id)

    def resolve_path(
        self,
        template_id: Optional[str] = None,
        template_name: Optional[str] = None,
        template_path: Optional[str] = None,
    ) -> Optional[str]:
        if template_id:
            template = self.get(template_id)
            if not template:
                raise KeyError(f"Template id does not exist: {template_id}")
            return str(self._resolve_existing_path(template["file_path"]))
        if template_name:
            template = self.get_by_name(template_name)
            if not template:
                raise KeyError(f"Template name does not exist: {template_name}")
            return str(self._resolve_existing_path(template["file_path"]))
        if template_path:
            path = self._resolve_existing_path(template_path)
            if not path.exists():
                raise FileNotFoundError(f"Template path does not exist: {template_path}")
            if path.suffix.lower() == ".doc":
                return str(self._convert_doc_to_docx(path, uuid.uuid4().hex))
            if path.suffix.lower() != ".docx":
                raise ValueError("Template path must point to .docx or .doc")
            return str(path)
        default = self.get_default()
        return str(self._resolve_existing_path(default["file_path"])) if default else None

    def _resolve_existing_path(self, raw_path: str) -> Path:
        path = Path(raw_path)
        candidates = [path]
        if not path.is_absolute():
            candidates.append(self.project_root / path)
            candidates.append(self.project_root.parent / path)
        for candidate in candidates:
            if candidate.exists():
                return candidate.resolve()
        return path

    def _prepare_source(self, source: Path, template_id: str) -> Path:
        if source.suffix.lower() == ".docx":
            return source
        return self._convert_doc_to_docx(source, template_id)

    def _normalize_source_if_needed(self, source: Path, template_id: str) -> Path:
        normalized = self.template_dir / f"{template_id}.normalized.docx"
        try:
            if CourseTemplateNormalizer.normalize_if_course_template(str(source), str(normalized)):
                return normalized
        except Exception:
            if normalized.exists():
                normalized.unlink()
        return source

    def _convert_doc_to_docx(self, source: Path, template_id: str) -> Path:
        target = self.template_dir / f"{template_id}.converted.docx"
        errors = []

        try:
            import win32com.client  # type: ignore

            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            doc = word.Documents.Open(str(source.resolve()))
            doc.SaveAs(str(target.resolve()), FileFormat=16)
            doc.Close(False)
            word.Quit()
            if target.exists():
                return target
        except Exception as exc:
            errors.append(f"Word COM conversion failed: {exc}")

        for exe in ("soffice", "libreoffice"):
            try:
                result = subprocess.run(
                    [
                        exe,
                        "--headless",
                        "--convert-to",
                        "docx",
                        "--outdir",
                        str(self.template_dir),
                        str(source),
                    ],
                    capture_output=True,
                    text=True,
                    timeout=60,
                )
                converted = self.template_dir / f"{source.stem}.docx"
                if result.returncode == 0 and converted.exists():
                    if converted != target:
                        shutil.move(str(converted), str(target))
                    return target
                errors.append(f"{exe} conversion failed: {result.stderr or result.stdout}")
            except Exception as exc:
                errors.append(f"{exe} unavailable: {exc}")

        raise RuntimeError(
            "Cannot convert .doc template to .docx. Install Microsoft Word/pywin32 "
            "or LibreOffice, or upload a .docx template. " + " | ".join(errors)
        )

    @staticmethod
    def _row_to_dict(row) -> Dict:
        data = dict(row)
        data["is_default"] = bool(data["is_default"])
        return data
