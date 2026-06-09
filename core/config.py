import os
from pathlib import Path
from typing import Iterable

from dotenv import load_dotenv

PROJECT_ROOT = Path(__file__).resolve().parent.parent
ENV_FILENAMES = (".env", "DEEPSEEK_API_KEY.env", "Search_API_KEY.env")


def load_project_env(project_root: str | Path = PROJECT_ROOT, filenames: Iterable[str] = ENV_FILENAMES) -> None:
    """Load local env files without overriding values already set by the shell."""
    root = Path(project_root)
    for filename in filenames:
        env_path = root / filename
        if env_path.exists():
            load_dotenv(dotenv_path=env_path, override=False)


def require_env(name: str, project_root: str | Path = PROJECT_ROOT) -> str:
    load_project_env(project_root)
    value = os.environ.get(name)
    if value:
        return value
    raise RuntimeError(
        f"{name} is not set. Set it in your shell or copy .env.example to .env "
        "and fill in your own value. Never commit real API keys."
    )
