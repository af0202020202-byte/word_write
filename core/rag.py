"""RAG 模块：读取 Spliter 划分后的章节，构建向量索引，提供语义检索"""
import json
import pickle
import threading
import numpy as np
from pathlib import Path
from typing import List, Optional, Tuple

from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity

from core.models import SectionData


class RAG:
    """检索增强生成：索引用户上传文档的章节，为 Renderer 提供上下文"""

    def __init__(self, index_dir: str = ""):
        self.index_dir = Path(index_dir) if index_dir else (
            Path(__file__).resolve().parent.parent / "data" / "rag_index"
        )
        self.index_dir.mkdir(parents=True, exist_ok=True)

        self.sections: List[SectionData] = []
        self._vectorizer: Optional[TfidfVectorizer] = None
        self._tfidf_matrix: Optional[np.ndarray] = None
        self._semantic_embeddings: Optional[np.ndarray] = None
        self._semantic_building = False

    # ── 构建索引 ───────────────────────────────────────────

    def build_index(self, sections: List[SectionData]):
        """用 TF-IDF（必选，同步）+ 语义向量（可选，后台）构建索引"""
        self.sections = sections
        texts = []
        for s in sections:
            paragraph_text = "\n".join(
                p.text for p in s.paragraphs
            )

            full_text = f"""    
标题：{s.title}            

样式：{s.style}

文档类型:{s.document_type}

内容:{paragraph_text}

            """
            texts.append(full_text)

        # TF-IDF（始终可用，同步构建）
        has_cjk = any('一' <= c <= '鿿' for t in texts for c in t)
        self._vectorizer = TfidfVectorizer(
            max_features=5000,
            analyzer="char",
            ngram_range=(2, 4) if has_cjk else (1, 2),
        )
        self._tfidf_matrix = self._vectorizer.fit_transform(texts)

        # 先保存 TF-IDF 索引，上传接口不等待语义向量
        self._save(semantic=False)

        total_chars = sum(len(t) for t in texts)
        if total_chars > 50000 or len(texts) > 40:
            self._semantic_embeddings = None
            self._semantic_building = False
            return

        # 语义向量（ollama，后台构建，不阻塞）
        self._semantic_embeddings = None
        self._semantic_building = True
        t = threading.Thread(target=self._build_semantic_bg, args=(texts,), daemon=True)
        t.start()

    def _build_semantic_bg(self, texts: List[str]):
        """后台线程：构建语义向量"""
        try:
            import ollama
            all_embs = []
            for text in texts:
                resp = ollama.embed(model="bge-m3:567m", input=text)
                all_embs.append(resp["embeddings"][0])
            embs = np.array(all_embs, dtype=np.float32)
            norms = np.linalg.norm(embs, axis=1, keepdims=True)
            self._semantic_embeddings = embs / norms
            # 语义向量就绪后追加保存
            np.save(str(self.index_dir / "semantic_embeddings.npy"), self._semantic_embeddings)
        except Exception:
            self._semantic_embeddings = None
        finally:
            self._semantic_building = False

    def _load(self):
        if not (self.index_dir / "sections.pkl").exists():
            return

        try:
            with open(self.index_dir / "sections.pkl", "rb") as f:
                self.sections = pickle.load(f)
            with open(self.index_dir / "vectorizer.pkl", "rb") as f:
                self._vectorizer = pickle.load(f)
            with open(self.index_dir / "tfidf_matrix.pkl", "rb") as f:
                self._tfidf_matrix = pickle.load(f)

            sem_path = self.index_dir / "semantic_embeddings.npy"
            if sem_path.exists():
                self._semantic_embeddings = np.load(str(sem_path))

        except Exception as e:
            print(f"RAG 索引加载失败，已忽略旧索引: {e}")
            self.clear()        

    # ── 检索 ───────────────────────────────────────────────

    def retrieve(self, query: str, top_k: int = 3, timeout: float = 0) -> List[Tuple[SectionData, float]]:
        """检索最相关的 top_k 个章节，返回 (SectionData, 相似度) 列表

        timeout: 等待语义向量构建的最大秒数（0 表示不等待，直接用 TF-IDF）
        """
        if not self.sections or self._tfidf_matrix is None:
            self._load()

        results = []

        # 语义检索（首选，等后台构建完成）
        if self._semantic_embeddings is not None or (self._semantic_building and timeout > 0):
            try:
                import ollama

                # 如果后台还在构建，等待 timeout 秒
                if self._semantic_building and self._semantic_embeddings is None:
                    waited = 0
                    while self._semantic_building and self._semantic_embeddings is None and waited < timeout:
                        import time
                        time.sleep(0.5)
                        waited += 0.5

                if self._semantic_embeddings is not None:
                    q_vec = ollama.embed(model="bge-m3:567m", input=query)["embeddings"][0]
                    q_vec = np.array(q_vec, dtype=np.float32)
                    q_vec = q_vec / np.linalg.norm(q_vec)
                    scores = self._semantic_embeddings @ q_vec
                    top = np.argsort(scores)[-top_k:][::-1]
                    for i in top:
                        results.append((self.sections[i], float(scores[i])))
                    return results
            except Exception:
                pass  # fall through to TF-IDF

        # TF-IDF 检索（降级）
        q_vec = self._vectorizer.transform([query])
        scores = cosine_similarity(q_vec, self._tfidf_matrix)[0]
        top = np.argsort(scores)[-top_k:][::-1]
        for i in top:
            if scores[i] > 0.01:
                results.append((self.sections[i], float(scores[i])))

        return results

    def retrieve_text(self, query: str, top_k: int = 3) -> str:
        """检索并格式化为文本，供 LLM prompt 使用"""
        results = self.retrieve(query, top_k)
        if not results:
            return ""

        lines = ["以下是从参考文档中检索到的相关内容：\n"]
        for i, (sec, score) in enumerate(results, 1):
            title = getattr(sec, "title", f"章节{i}")
            lines.append(f"[{i}] {title} (相关度: {score:.2f})")

            preview = ""
            paragraphs = getattr(sec, "paragraphs", None)

            if paragraphs:
                try:
                    preview = "\n".join(
                        getattr(p, "text", str(p)) for p in paragraphs
                    )[:1500]
                except Exception:
                    preview = str(paragraphs)[:200]
            else:
                # 兼容旧索引 / 旧结构
                preview = getattr(sec, "content", "") or getattr(sec, "text", "") or str(sec)[:1500]

            lines.append(preview)

        return "\n".join(lines)

    # ── 持久化 ─────────────────────────────────────────────

    def reference_text(self, query: str = "", top_k: int = 5, max_chars: int = 12000) -> str:
        """Return uploaded-reference context quickly, even for source-code txt files."""
        chunks: List[str] = []
        if query:
            retrieved = self.retrieve_text(query, top_k=top_k)
            if retrieved:
                chunks.append(retrieved)

        used_titles = set()
        for section in self.sections[:top_k]:
            title = getattr(section, "title", "")
            if title in used_titles:
                continue
            used_titles.add(title)
            paragraphs = getattr(section, "paragraphs", None) or []
            body = "\n".join(getattr(p, "text", str(p)) for p in paragraphs)
            if body.strip():
                chunks.append(f"[上传资料] {title}\n{body[:2500]}")

        return "\n\n".join(chunks)[:max_chars]

    def retrieve_text_if_contains(
        self,
        query: str,
        required_keywords: List[str],
        top_k: int = 5,
    ) -> str:
        """Return retrieved text only when a matched chunk contains one of the keywords."""
        results = self.retrieve(query, top_k)
        if not results:
            return ""

        matched = []
        for sec, score in results:
            title = getattr(sec, "title", "")
            paragraphs = getattr(sec, "paragraphs", None) or []
            body = "\n".join(getattr(p, "text", str(p)) for p in paragraphs)
            chunk_text = f"{title}\n{body}"
            if any(keyword and keyword in chunk_text for keyword in required_keywords):
                matched.append((sec, score))

        if not matched:
            return ""

        lines = []
        for i, (sec, score) in enumerate(matched, 1):
            title = getattr(sec, "title", f"章节{i}")
            paragraphs = getattr(sec, "paragraphs", None) or []
            preview = "\n".join(getattr(p, "text", str(p)) for p in paragraphs)[:500]
            if any(keyword and keyword in title for keyword in required_keywords):
                lines.append(title)
            lines.append(preview)
        return "\n\n".join(line for line in lines if line.strip())

    def _save(self, semantic: bool = True):
        with open(self.index_dir / "sections.pkl", "wb") as f:
            pickle.dump(self.sections, f)
        with open(self.index_dir / "vectorizer.pkl", "wb") as f:
            pickle.dump(self._vectorizer, f)
        with open(self.index_dir / "tfidf_matrix.pkl", "wb") as f:
            pickle.dump(self._tfidf_matrix, f)
        if semantic and self._semantic_embeddings is not None:
            np.save(str(self.index_dir / "semantic_embeddings.npy"), self._semantic_embeddings)

    def has_index(self) -> bool:
        return (
            (self.index_dir / "sections.pkl").exists()
            and (self.index_dir / "vectorizer.pkl").exists()
            and (self.index_dir / "tfidf_matrix.pkl").exists()
        )

    def clear(self):
        """清空索引（重新上传文档时使用）"""
        import shutil
        if self.index_dir.exists():
            shutil.rmtree(str(self.index_dir))
        self.index_dir.mkdir(parents=True, exist_ok=True)
        self.sections = []
        self._vectorizer = None
        self._tfidf_matrix = None
        self._semantic_embeddings = None
