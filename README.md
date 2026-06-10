# Word Write Agent

Word Write Agent 是一个本地运行的 Word 文档生成助手。它可以根据用户需求、参考文档、上传图片和 Word 模板生成结构化文档，包含 CLI 流程和 FastAPI Web 页面。

如果要使用格式渲染，请参考仓库中的 `template.docx` 修改需要的 Word 模板和占位符。模板占位符会影响最终文档的章节、字段和图片插入位置，建议先复制一份模板再按自己的文档格式调整。

## 页面预览

### 上传参考材料

![上传页面](docs/images/upload-page.png)

上传页面用于导入参考文档和文档配图。参考文档会被解析为可检索内容，图片可以在生成文档时作为配图素材使用。

### 规划文档结构

![规划页面](docs/images/plan-page.png)

规划页面用于输入文档需求，系统会根据描述生成文档标题、摘要和章节结构，作为后续渲染的基础。

### 生成 Word 文档

![生成页面](docs/images/render-page.png)

生成页面展示当前规划预览，并支持选择数据库模板、上传模板、填写自定义文件名，以及使用 `docxtpl` 模板进行格式化渲染。

## 安全说明

本仓库不会包含真实 API Key、运行日志、上传文件、生成文档、本地数据库或 vendored dependencies。运行前请在本地配置自己的密钥或模型服务地址。

如果真实密钥曾经被提交到任何公开仓库历史中，请到对应服务商后台轮换密钥后再公开项目。

## 要求

- Python 3.10+
- 适合你的 LLM API 或本地模型服务
- 以 SerpAPI 为主的搜索 API，仅在使用联网搜索功能时需要
- LibreOffice，可选，推荐用于 `.doc` 文件转换

## 安装

```bash
python -m venv .venv
.\.venv\Scripts\activate
pip install -r requirements.txt
copy .env.example .env
```

编辑 `.env`，填入你自己的配置：

```dotenv
DEEPSEEK_API_KEY=your-llm-api-key
SEARCH_API_KEY=your-search-api-key
```

当前示例代码默认使用 DeepSeek 的 OpenAI-compatible API。如果你要接入其他 LLM API 或本地模型，可以在 `app/main.py` 和 `web/app.py` 中替换 `ChatOpenAI` 的 `model`、`openai_api_base` 和密钥读取方式。

同名 shell 环境变量会优先于 `.env` 文件。

## 运行 Web 页面

```bash
python run_web.py
```

然后打开：

```text
http://127.0.0.1:8000
```

## 运行 CLI

```bash
python -m app.main
```

## 项目结构

- `app/`: CLI 流程和上传辅助逻辑
- `web/`: FastAPI 应用和浏览器页面
- `core/`: 文档规划、渲染、RAG、模板管理和配置读取
- `tools/`: 可选外部工具，例如搜索 API
- `template.docx`: 示例 Word 模板

## 不提交的本地文件

以下内容默认只保留在本地：

- `.env` 和 `*.env`
- `upload/`、`outputs/`、`image/`、`data/` 和 `logs/`
- `*.log`、`*.db` 和 `*.sqlite3`
- `.vendor/`
