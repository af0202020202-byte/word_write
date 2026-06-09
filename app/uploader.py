"""文件上传模块：将用户指定的文件/图片复制到对应目录"""
import shutil
from pathlib import Path
from typing import Dict, List


class Uploader:
    """文件上传器（文档 → upload/，图片 → image/）"""

    IMAGE_EXT = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp"}

    def __init__(self, upload_dir: str = ""):
        self.upload_dir = Path(upload_dir) if upload_dir else (
            Path(__file__).resolve().parent.parent / "upload"
        )
        self.upload_dir.mkdir(parents=True, exist_ok=True)
        self.image_dir = Path(__file__).resolve().parent.parent / "image"
        self.image_dir.mkdir(parents=True, exist_ok=True)

    # ── 文档 ─────────────────────────────────────────────

    def from_local(self, file_path: str) -> Path:
        """从本地路径复制文件到 upload/ 目录"""
        src = Path(file_path).resolve()
        if not src.exists():
            raise FileNotFoundError(f"文件不存在: {src}")
        if not src.is_file():
            raise ValueError(f"路径不是文件: {src}")

        dest = self.upload_dir / src.name
        if dest.exists():
            dest = self._unique_path(dest)

        shutil.copy2(src, dest)
        print(f"  文件已上传: {src} → {dest}")
        return dest

    def list_files(self) -> List[Path]:
        """列出所有已上传的文档"""
        return sorted(
            f for f in self.upload_dir.iterdir()
            if f.is_file() and f.suffix.lower() in (".doc", ".docx", ".txt", ".md", ".pdf")
        )

    # ── 图片 ─────────────────────────────────────────────

    def upload_image(self, image_path: str) -> Path:
        """从本地路径复制图片到 image/ 目录"""
        src = Path(image_path).resolve()
        if not src.exists():
            raise FileNotFoundError(f"图片不存在: {src}")
        if not src.is_file():
            raise ValueError(f"路径不是文件: {src}")
        if src.suffix.lower() not in self.IMAGE_EXT:
            raise ValueError(f"不支持的图片格式: {src.suffix}（支持 {self.IMAGE_EXT}）")

        dest = self.image_dir / src.name
        if dest.exists():
            dest = self._unique_path(dest)

        shutil.copy2(src, dest)
        print(f"  图片已上传: {src} → {dest}")
        return dest

    def list_images(self) -> List[Path]:
        """列出 image/ 目录下所有可用图片"""
        return sorted(
            f for f in self.image_dir.iterdir()
            if f.is_file() and f.suffix.lower() in self.IMAGE_EXT
        )

    def list_image_names(self) -> str:
        """返回图片列表的文本描述，供 Renderer 使用"""
        images = self.list_images()
        if not images:
            return ""
        lines = ["可用的本地图片："]
        lines += [f"  - {f.name}" for f in images]
        return "\n".join(lines)

    def clear_uploads(self, include_documents: bool = True, include_images: bool = True) -> Dict[str, List[str]]:
        """删除本次流程使用的上传文档和图片，保留生成出的 Word 文档。"""
        deleted = {"documents": [], "images": []}

        if include_documents:
            for path in self.list_files():
                if self._delete_file_in_dir(path, self.upload_dir):
                    deleted["documents"].append(path.name)

        if include_images:
            for path in self.list_images():
                if self._delete_file_in_dir(path, self.image_dir):
                    deleted["images"].append(path.name)

        return deleted

    # ── 通用 ─────────────────────────────────────────────

    @staticmethod
    def _delete_file_in_dir(path: Path, root: Path) -> bool:
        root = root.resolve()
        target = path.resolve()
        if target.parent != root or not target.is_file():
            return False
        target.unlink()
        return True

    @staticmethod
    def _unique_path(dest: Path) -> Path:
        """文件名冲突时自动追加编号"""
        stem = dest.stem
        suffix = dest.suffix
        counter = 1
        while dest.exists():
            dest = dest.parent / f"{stem}_{counter}{suffix}"
            counter += 1
        return dest
