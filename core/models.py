from pydantic import BaseModel, Field
from typing import List, Optional


class Section(BaseModel):
    """单个章节的规划"""
    title: str = Field(description="章节标题")
    level: int = Field(default=1, description="标题级别，1=一级标题，2=二级标题，依此类推")
    content_outline: str = Field(description="该章节的内容大纲，详细描述需要撰写的内容要点")
    key_points: List[str] = Field(default=[], description="该章节的关键要点列表")
    needs_search: bool = Field(default=False, description="是否需要网络搜索获取信息")
    search_queries: List[str] = Field(default=[], description="搜索关键词列表，当 needs_search=True 时必填")
    image_count: int = Field(default=0, description="需要插入的图片数量：0=不需要图片，1=插入一张，2+=插入多张")
    image_description: str = Field(default="", description="需要的图片内容描述，当 image_count>0 时填写")

class ParagraphData(BaseModel):
    """文档段落数据（由 Spliter 从文件中提取，正文内容，段落格式，是否包含图片，段落所属章节类型）"""
    text: str = Field(description="段落文本内容")
    style: str = Field(default="", description="段落的格式样式，如：正文、引用、列表项等")
    has_image: bool = Field(default=False, description="该段落是否包含图片内容")
    section_type: str = Field(default="", description="该段落所属章节类型，如：实验报告、科普文章、商业计划书等")

class SectionData(BaseModel):
    """文档章节数据（由 Spliter 从文件中提取，标题→内容 配对，章节写作风格，章节内容类型，是否包含图片，章节写作模板，章节所属文档类型）"""
    title: str = Field(description="章节标题")
    paragraphs: List[ParagraphData] = Field(default_factory=list, description="该章节包含的段落列表")
    level: int = Field(default=1, description="标题级别")
    style:str = Field(default="", description="该章节的写作风格提示，如：正式、半正式、实验报告、通俗科普等")
    section_type: str = Field(default="text", description="章节内容类型，如：text、code、list 等")
    has_image: bool = Field(default=False, description="该章节是否包含图片内容")
    template_name: str = Field(default="", description="该章节使用的写作模板名称，如：实验报告模板、科普文章模板等")
    document_type: str = Field(default="", description="该章节所属文档类型，如：实验报告、科普文章、商业计划书等")

class DocumentPlan(BaseModel):
    """完整的文档规划"""
    title: str = Field(description="文档标题")
    purpose: str = Field(description="文档目的和用途")
    target_audience: str = Field(description="目标读者群体")
    overall_style: str = Field(description="整体写作风格，如：正式、半正式、技术文档、通俗科普等")
    sections: List[Section] = Field(description="文档章节列表（按阅读顺序）")

    def summary(self) -> str:
        """生成人类可读的规划摘要"""
        lines = [
            f"文档标题：{self.title}",
            f"目的：{self.purpose}",
            f"目标读者：{self.target_audience}",
            f"风格：{self.overall_style}",
            f"章节数：{len(self.sections)}",
            "",
            "章节规划：",
        ]
        for i, sec in enumerate(self.sections, 1):
            search_tag = " [需要搜索]" if sec.needs_search else ""
            image_tag = f" [配图×{sec.image_count}]" if sec.image_count > 0 else ""
            indent = "  " * (sec.level - 1)
            lines.append(f"{indent}{i}. {sec.title} (L{sec.level}){search_tag}{image_tag}")
            lines.append(f"{indent}   内容：{sec.content_outline[:100]}{'...' if len(sec.content_outline) > 100 else ''}")
            if sec.key_points:
                for kp in sec.key_points:
                    lines.append(f"{indent}   - {kp}")
        return "\n".join(lines)

