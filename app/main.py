import os
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from langchain_openai import ChatOpenAI
from core.config import require_env
from core.planner import Planner
from core.renderer import Renderer
from core.history import HistoryManager
from core.spliter import Spliter
from core.rag import RAG
from core.template_store import TemplateStore
from core.docx_quality import validate_docx
from app.uploader import Uploader
from core.docxtpl_renderer import DocxTplRenderer

OUTPUT_DIR = str(Path(__file__).parent.parent / "outputs" / "documents")


def build_llm():
    api_key = require_env("DEEPSEEK_API_KEY")
    return ChatOpenAI(
        model="deepseek-chat",
        openai_api_base="https://api.deepseek.com",
        openai_api_key=api_key,
        temperature=0.3,
    )


def upload_step(uploader: Uploader) -> RAG | None:
    """可选：上传参考文件，构建 RAG 索引"""
    print("\n" + "=" * 60)
    print("  上传参考文件（可选）")
    print("=" * 60)

    existing = uploader.list_files()
    if existing:
        print(f"  upload/ 中已有 {len(existing)} 个文件:")
        for f in existing:
            print(f"    - {f.name}")

    choice = input("\n是否上传参考文件？(y/N): ").strip().lower()
    if choice not in ("y", "yes"):
        return None

    rag = RAG()
    path = input("请输入文件路径: ").strip()
    if path:
        try:
            saved = uploader.from_local(path)
            print("\n文件章节预览:")
            sections = Spliter.split(str(saved))
            print(Spliter.preview(sections))

            if sections:
                rag.clear()
                rag.build_index(sections)
                print(f"\n  RAG 索引已构建: {len(sections)} 个章节")
                return rag
        except Exception as e:
            print(f"  上传失败: {e}")

    return None


def image_upload_step(uploader: Uploader):
    """可选：上传图片到 image/"""
    print("\n" + "=" * 60)
    print("  上传图片（可选，供文档配图使用）")
    print("=" * 60)

    existing = uploader.list_images()
    if existing:
        print(f"  image/ 中已有 {len(existing)} 张图片:")
        for img in existing:
            print(f"    - {img.name}")

    choice = input("\n是否上传图片？(y/N): ").strip().lower()
    if choice in ("y", "yes"):
        path = input("请输入图片路径: ").strip()
        if path:
            try:
                uploader.upload_image(path)
            except Exception as e:
                print(f"  上传失败: {e}")


def planner_step(llm) -> tuple[Path, str]:
    """Planner：需求 → 结构化规划，返回 (plan_path, user_input)"""
    planner = Planner(llm)
    print("\n" + "=" * 60)
    print("  Phase 1: Planner — 文档规划")
    print("=" * 60)
    user_input = input("\n请输入您的文档需求：\n> ")

    plan_path = Path(__file__).parent.parent / "data" / "plan.json"
    print("\n正在分析需求并生成规划...")
    plan = planner.plan_and_save(user_input, output_path=str(plan_path))

    print("\n" + "=" * 60)
    print("  生成的文档规划")
    print("=" * 60)
    print(plan.summary())
    return plan_path, user_input


def renderer_step(
    llm,
    plan_path: Path,
    history: HistoryManager,
    session_id: str,
    rag: RAG = None,
    user_input: str = "",
    use_docxtpl: bool = False,
    template_path: str = "",
) -> str:
    """Renderer：规划 → Word 文档"""

    plan = Planner.load_plan(str(plan_path))
    print("\n" + "=" * 60)
    print("  Phase 2: Renderer — 文档生成")
    print("=" * 60)
    print(f"共 {len(plan.sections)} 个章节，开始生成...\n")

    if use_docxtpl:
        if not template_path:
            template_path = TemplateStore().resolve_path() or ""
        renderer = DocxTplRenderer(
            llm=llm,
            output_dir=OUTPUT_DIR,
            rag=rag,
            template_path=template_path,
            history=history,
            user_input=user_input,
        )

        # 这里是模板中的固定字段
        fixed_values = {
            "school_title": "XXXX学校计算机学院实验报告",
            "course_name": "网络空间安全技术",
            "submit_date": "2026年5月9日",
            "grade": "",
            "experiment_name": plan.title,
            "teacher": "许冠英",
            "student_name": "xxx",
            "student_id": "xxx",
            "class_name": "xxx",
            "experiment_type": "算法实现",
            "location": "金城楼413",
            "experiment_date": "2026年5月9日",
            "signature": "xxxx",
            "signature_date": "2026年5月9日",
        }

        doc_path = renderer.render(
            plan=plan,
            filename="实验报告.docx",
            fixed_values=fixed_values,
        )
    else:
        renderer = Renderer(
            llm,
            output_dir=OUTPUT_DIR,
            history=history,
            rag=rag,
        )
        doc_path = renderer.render(
            plan,
            session_id=session_id,
            user_input=user_input,
        )

    # 保存工作总结
    history.add_work_summary(
        session_id=session_id,
        document_title=plan.title,
        document_path=doc_path,
        section_count=len(plan.sections),
        plan_snapshot=plan.summary(),
    )
    quality = validate_docx(doc_path)
    if quality["ok"]:
        print("文档质量检查通过：未发现未替换占位符。")
    else:
        print("文档质量检查发现问题：")
        for issue in quality["issues"]:
            print(f"  - {issue}")
    return doc_path


def main():
    llm = build_llm()
    history = HistoryManager()
    session_id = history.generate_session_id()
    uploader = Uploader()

    print("=" * 60)
    print("  Word Write Agent — Planner / Renderer Pipeline")
    print("=" * 60)
    print(f"  会话 ID: {session_id}")

    # 最近工作总结
    recent = history.get_recent_work(3)
    if recent:
        print(f"  最近完成的工作:")
        for w in recent:
            print(f"    [{w['created_at']}] {w['document_title']} ({w['section_count']} 节)")

    # Step 0: 上传文件（可选）
    rag = upload_step(uploader)

    # Step 0.5: 上传图片（可选）
    image_upload_step(uploader)

    # Step 1: Planner
    plan_path, user_input = planner_step(llm)

    # Step 2: Renderer
    print()
    proceed = input("是否继续生成 Word 文档？(Y/n): ").strip().lower()
    if proceed in ("", "y", "yes"):

        mode = input("请选择生成模式：1=原始 Renderer，2=docxtpl 模板渲染 (默认2): ").strip()
        use_docxtpl = (mode in ("", "2"))

        template_path = ""
        if use_docxtpl:
            default_template = TemplateStore().resolve_path() or str(Path(__file__).parent.parent / "template.docx")
            template_path = input(
                f"请输入 docxtpl 模板路径（直接回车使用默认：{default_template}）: "
            ).strip()
            if not template_path:
                template_path = default_template

        doc_path = renderer_step(
            llm=llm,
            plan_path=plan_path,
            history=history,
            session_id=session_id,
            rag=rag,
            user_input=user_input,
            use_docxtpl=use_docxtpl,
            template_path=template_path,
        )
        cleanup = uploader.clear_uploads()
        if rag:
            rag.clear()
        deleted_docs = len(cleanup["documents"])
        deleted_images = len(cleanup["images"])
        print(f"\n✅ 文档已保存至: {doc_path}")
        print(f"已清理上传文件: 文档 {deleted_docs} 个，图片 {deleted_images} 张")
    else:
        print("已跳过文档生成。规划文件保存在 data/plan.json")

    history.close()

if __name__ == "__main__":
    main()
