import os
import sys
import json
import sqlite3
import threading
import time
import uuid
from pathlib import Path
from typing import Dict, Optional

# ── path: 让 from core.* / from app.* 能找到 ──
_project_root = str(Path(__file__).resolve().parent.parent)
if _project_root not in sys.path:
    sys.path.insert(0, _project_root)
_vendor_dir = str(Path(_project_root) / ".vendor")
if Path(_vendor_dir).exists() and _vendor_dir not in sys.path:
    sys.path.append(_vendor_dir)

from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import HTMLResponse, FileResponse
from pydantic import BaseModel
import uvicorn

from langchain_openai import ChatOpenAI
from core.config import require_env
from core.planner import Planner
from core.renderer import Renderer
from core.docxtpl_renderer import DocxTplRenderer
from core.history import HistoryManager
from core.template_store import TemplateStore
from core.spliter import Spliter
from core.rag import RAG
from core.docx_quality import validate_docx
from app.uploader import Uploader

# ── LLM 初始化 ─────────────────────────────────────────────
api_key = require_env("DEEPSEEK_API_KEY", project_root=_project_root)

llm = ChatOpenAI(
    model="deepseek-chat",
    openai_api_base="https://api.deepseek.com",
    openai_api_key=api_key,
    temperature=0.3,
)

history = HistoryManager()
template_store = TemplateStore(project_root=_project_root)
uploader = Uploader()
rag = RAG()
planner = Planner(llm)
render_jobs: Dict[str, Dict[str, object]] = {}
render_jobs_lock = threading.Lock()
output_dir = str(Path(_project_root) / "outputs" / "documents")
Path(output_dir).mkdir(parents=True, exist_ok=True)

# ── FastAPI ────────────────────────────────────────────────
app = FastAPI(title="Word Write Agent", version="2.0")


# ======================== 页面 ============================

@app.get("/", response_class=HTMLResponse)
async def index():
    html_path = Path(__file__).parent / "templates" / "index.html"
    return HTMLResponse(content=html_path.read_text(encoding="utf-8"))


# ======================== 文件 / 图片上传 =================

@app.post("/api/upload/document")
async def upload_document(file: UploadFile = File(...)):
    import uuid
    orig_name = file.filename or "document"
    ext = Path(orig_name).suffix.lower()
    if ext not in (".doc", ".docx", ".txt", ".md", ".pdf"):
        ext = ".doc"  # 默认当作 .doc 处理
    safe_name = f"{uuid.uuid4().hex}{ext}"
    dest = uploader.upload_dir / safe_name
    content = await file.read()
    dest.write_bytes(content)
    # Spliter + RAG
    try:
        sections = Spliter.split(str(dest))
    except Exception as e:
        raise HTTPException(400, f"文档解析失败: {e}") from e
    if sections:
        rag.clear()
        rag.build_index(sections)
    return {
        "path": str(dest),
        "filename": orig_name,
        "sections": [
            {"title": s.title, "level": s.level, "content_preview": " ".join(p.text for p in s.paragraphs)[:120]}
            for s in sections
        ],
        "rag_indexed": len(sections) > 0,
    }


@app.post("/api/upload/image")
async def upload_image(file: UploadFile = File(...)):
    ext = Path(file.filename).suffix.lower()
    if ext not in Uploader.IMAGE_EXT:
        raise HTTPException(400, f"不支持的图片格式: {ext}")
    dest = uploader.image_dir / file.filename
    content = await file.read()
    dest.write_bytes(content)
    return {"path": str(dest), "filename": file.filename}


@app.get("/api/files")
async def list_files():
    return {
        "files": [{"name": f.name, "path": str(f)} for f in uploader.list_files()],
        "images": [{"name": f.name, "path": str(f)} for f in uploader.list_images()],
    }


# ======================== Planner ==========================

class PlannerRequest(BaseModel):
    user_input: str


@app.post("/api/planner")
async def run_planner(req: PlannerRequest):
    plan_path = Path(_project_root) / "data" / "plan.json"
    try:
        plan = planner.plan_and_save(req.user_input, output_path=str(plan_path))
        return {
            "success": True,
            "plan": plan.model_dump(),
            "summary": plan.summary(),
        }
    except Exception as e:
        raise HTTPException(500, f"规划生成失败: {e}")


@app.get("/api/plan")
async def get_plan():
    plan_path = Path(_project_root) / "data" / "plan.json"
    if not plan_path.exists():
        return {"success": False, "message": "暂无规划"}
    plan = Planner.load_plan(str(plan_path))
    return {"success": True, "plan": plan.model_dump(), "summary": plan.summary()}


# ======================== Renderer =========================

class RenderRequest(BaseModel):
    filename: Optional[str] = None
    use_docxtpl: bool = False
    template_id: Optional[str] = None
    template_name: Optional[str] = None
    template_path: Optional[str] = None
    fixed_values: Optional[Dict[str, str]] = None
    cleanup_uploads: bool = True


class TemplateCreateRequest(BaseModel):
    name: str
    source_path: str
    description: str = ""
    is_default: bool = False


class TemplateDefaultRequest(BaseModel):
    template_id: str


@app.get("/api/templates")
async def list_templates():
    return {"templates": template_store.list_templates()}


@app.post("/api/templates")
async def create_template(req: TemplateCreateRequest):
    try:
        template = template_store.add_template(
            name=req.name,
            source_path=req.source_path,
            description=req.description,
            is_default=req.is_default,
        )
        return {"success": True, "template": template}
    except sqlite3.IntegrityError:
        raise HTTPException(400, "模板名称已存在，请换一个名称")
    except Exception as e:
        raise HTTPException(400, f"模板保存失败: {e}")


@app.post("/api/templates/upload")
async def upload_template(
    file: UploadFile = File(...),
    name: Optional[str] = Form(None),
    description: str = Form(""),
    is_default: bool = Form(False),
):
    ext = Path(file.filename or "").suffix.lower()
    if ext not in (".docx", ".doc"):
        raise HTTPException(400, "只支持 .docx 或 .doc 模板")
    tmp_name = f"{uuid.uuid4().hex}{ext}"
    tmp_path = Path(_project_root) / "upload" / tmp_name
    tmp_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path.write_bytes(await file.read())
    try:
        template = template_store.add_template(
            name=name or Path(file.filename or "template").stem,
            source_path=str(tmp_path),
            description=description,
            is_default=is_default,
        )
        return {"success": True, "template": template}
    except sqlite3.IntegrityError:
        raise HTTPException(400, "模板名称已存在，请换一个名称")
    except Exception as e:
        raise HTTPException(400, f"模板上传失败: {e}")
    finally:
        if tmp_path.exists():
            tmp_path.unlink()


@app.post("/api/templates/default")
async def set_default_template(req: TemplateDefaultRequest):
    try:
        return {"success": True, "template": template_store.set_default(req.template_id)}
    except KeyError:
        raise HTTPException(404, "模板不存在")


def _set_render_job(job_id: str, **updates):
    with render_jobs_lock:
        job = render_jobs.setdefault(job_id, {})
        job.update(updates)


def _run_render_job(job_id: str, req: RenderRequest):
    started_at = time.time()
    _set_render_job(job_id, status="running", message="正在生成 Word 文档")
    try:
        plan_path = Path(_project_root) / "data" / "plan.json"
        plan = Planner.load_plan(str(plan_path))
        session_id = history.generate_session_id()
        template_path = template_store.resolve_path(
            template_id=req.template_id,
            template_name=req.template_name,
            template_path=req.template_path,
        )

        if req.use_docxtpl:
            renderer = DocxTplRenderer(
                llm=llm,
                output_dir=output_dir,
                rag=rag,
                template_path=template_path,
                history=history,
                user_input="",
            )
            fixed_values = req.fixed_values or {"experiment_name": plan.title}
            doc_path = renderer.render(
                plan,
                filename=req.filename,
                fixed_values=fixed_values,
            )
        else:
            renderer = Renderer(
                llm,
                output_dir=output_dir,
                history=history,
                rag=rag,
                template_path=template_path,
            )
            doc_path = renderer.render(plan, filename=req.filename, session_id=session_id)
        quality = validate_docx(doc_path)
        history.add_work_summary(
            session_id=session_id,
            document_title=plan.title,
            document_path=doc_path,
            section_count=len(plan.sections),
            plan_snapshot=plan.summary(),
        )
        cleanup = {"documents": [], "images": []}
        if req.cleanup_uploads:
            cleanup = uploader.clear_uploads()
            rag.clear()
        _set_render_job(
            job_id,
            status="done",
            success=True,
            message="文档生成完成" if quality["ok"] else "文档生成完成，但质量检查发现问题",
            doc_path=doc_path,
            quality=quality,
            session_id=session_id,
            cleanup=cleanup,
            elapsed_seconds=round(time.time() - started_at, 1),
        )
    except Exception as e:
        _set_render_job(
            job_id,
            status="error",
            success=False,
            message=f"文档生成失败: {e}",
            elapsed_seconds=round(time.time() - started_at, 1),
        )


@app.post("/api/renderer")
async def run_renderer(req: RenderRequest):
    plan_path = Path(_project_root) / "data" / "plan.json"
    if not plan_path.exists():
        raise HTTPException(400, "请先生成规划")

    job_id = uuid.uuid4().hex
    _set_render_job(
        job_id,
        status="queued",
        success=None,
        message="任务已提交",
        created_at=time.time(),
    )
    thread = threading.Thread(target=_run_render_job, args=(job_id, req), daemon=True)
    thread.start()
    return {"success": True, "job_id": job_id, "status": "queued"}


@app.get("/api/renderer/jobs/{job_id}")
async def get_render_job(job_id: str):
    with render_jobs_lock:
        job = render_jobs.get(job_id)
        if not job:
            raise HTTPException(404, "生成任务不存在")
        return {"job_id": job_id, **job}


@app.post("/api/uploads/cleanup")
async def cleanup_uploads():
    cleanup = uploader.clear_uploads()
    rag.clear()
    return {"success": True, "cleanup": cleanup}


# ======================== History ==========================

# ======================== History ==========================

@app.get("/api/history")
async def get_history():
    recent = history.get_recent_work(10)
    return {"history": recent}


@app.get("/api/history/{session_id}/calls")
async def get_tool_calls(session_id: str):
    calls = history.get_tool_calls(session_id)
    return {"session_id": session_id, "calls": calls}


# ======================== RAG ==========================

@app.get("/api/rag/status")
async def rag_status():
    return {"has_index": rag.has_index(), "section_count": len(rag.sections) if rag.sections else 0}


# ======================== 下载 ============================

@app.get("/api/download")
async def download_doc(path: str = ""):
    if not path or not Path(path).exists():
        raise HTTPException(404, "文件不存在")
    return FileResponse(path, filename=Path(path).name)


# ======================== 启动 ============================

if __name__ == "__main__":
    uvicorn.run("web.app:app", host="127.0.0.1", port=8000, reload=True)
