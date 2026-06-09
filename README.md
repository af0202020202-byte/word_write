# Word Write Agent

Word Write Agent is a local document generation assistant for drafting Word documents from user requirements, reference documents, uploaded images, and Word templates. It includes a CLI flow and a FastAPI web interface.

## Safety Note

This repository intentionally does not include real API keys, runtime logs, uploaded files, generated documents, local databases, or vendored dependencies. Configure your own keys locally before running the app.

If a real key was ever committed to a repository history, rotate that key in the provider dashboard before making the repository public.

## Requirements

- Python 3.10+
- DeepSeek API key
- SerpAPI key, only needed for web search features
- LibreOffice, optional but recommended for handling `.doc` conversion

## Setup

```bash
python -m venv .venv
.\.venv\Scripts\activate
pip install -r requirements.txt
copy .env.example .env
```

Edit `.env` and fill in your own values:

```dotenv
DEEPSEEK_API_KEY=your-deepseek-key
SEARCH_API_KEY=your-serpapi-key
```

You can also set the same values as shell environment variables. Shell variables take priority over `.env`.

## Run The Web App

```bash
python run_web.py
```

Then open:

```text
http://127.0.0.1:8000
```

## Run The CLI

```bash
python -m app.main
```

## Project Layout

- `app/`: CLI flow and upload helpers
- `web/`: FastAPI app and browser UI
- `core/`: planning, rendering, RAG, template handling, and configuration helpers
- `tools/`: optional external tools such as web search
- `template.docx`: sample Word template

## Files Not Committed

The following are local-only by design:

- `.env` and `*.env`
- `upload/`, `outputs/`, `image/`, `data/`, and `logs/`
- `*.log`, `*.db`, and `*.sqlite3`
- `.vendor/`
