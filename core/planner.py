import json
import re
from pathlib import Path
from typing import Optional

from langchain_core.messages import HumanMessage, SystemMessage
from langchain_openai import ChatOpenAI

from core.models import DocumentPlan
from core.prompts import planner_system_prompt


class Planner:
    """文档规划器：分析用户需求，生成结构化文档规划"""

    def __init__(self, llm: ChatOpenAI):
        self.llm = llm

    def plan(self, user_input: str, plan_prompt: Optional[str] = None) -> DocumentPlan:
        """分析用户需求并生成文档规划"""
        system = plan_prompt or planner_system_prompt()

        json_schema = DocumentPlan.model_json_schema()
        schema_hint = (
            "请严格按照以下 JSON Schema 输出规划（只输出 JSON，不要包含 markdown 代码块标记）：\n"
            f"{json.dumps(json_schema, indent=2, ensure_ascii=False)}"
        )

        messages = [
            SystemMessage(content=system),
            HumanMessage(content=f"用户需求：\n{user_input}\n\n{schema_hint}"),
        ]

        response = self.llm.invoke(
            messages,
            response_format={"type": "json_object"},
        )

        raw = response.content
        raw = self._extract_json(raw)
        return DocumentPlan.model_validate(json.loads(raw))

    def plan_and_save(self, user_input: str, output_path: str = "") -> DocumentPlan:
        """生成规划并保存到 JSON 文件，供后续 RAG / Render 阶段使用"""
        plan = self.plan(user_input)

        path = Path(output_path) if output_path else Path.cwd() / "plan.json"
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(plan.model_dump_json(indent=2, ensure_ascii=False), encoding="utf-8")
        print(f"规划已保存到 {path}")
        return plan

    @staticmethod
    def load_plan(path: str) -> DocumentPlan:
        """从 JSON 文件加载规划"""
        data = json.loads(Path(path).read_text(encoding="utf-8"))
        return DocumentPlan.model_validate(data)

    @staticmethod
    def _extract_json(text: str) -> str:
        """从文本中提取 JSON（去除可能的 markdown 代码块标记）"""
        text = text.strip()
        # 去掉 ```json ... ``` 包装
        match = re.search(r"```(?:json)?\s*([\s\S]*?)```", text)
        if match:
            return match.group(1).strip()
        return text
