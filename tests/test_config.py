import os
import sys
import unittest
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from core.config import load_project_env, require_env


class ConfigTests(unittest.TestCase):
    def tearDown(self):
        os.environ.pop("DEEPSEEK_API_KEY", None)
        os.environ.pop("SEARCH_API_KEY", None)

    def test_load_project_env_reads_dotenv_without_overriding_existing_values(self):
        import tempfile

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            os.environ["DEEPSEEK_API_KEY"] = "from-shell"
            os.environ.pop("SEARCH_API_KEY", None)
            (root / ".env").write_text(
                "DEEPSEEK_API_KEY=from-file\nSEARCH_API_KEY=search-from-file\n",
                encoding="utf-8",
            )

            load_project_env(root)

            self.assertEqual(os.environ["DEEPSEEK_API_KEY"], "from-shell")
            self.assertEqual(os.environ["SEARCH_API_KEY"], "search-from-file")

    def test_require_env_explains_how_to_configure_missing_secret(self):
        import tempfile

        with tempfile.TemporaryDirectory() as tmp:
            os.environ.pop("DEEPSEEK_API_KEY", None)

            with self.assertRaisesRegex(RuntimeError, r"copy \.env\.example to \.env"):
                require_env("DEEPSEEK_API_KEY", project_root=Path(tmp))


if __name__ == "__main__":
    unittest.main()
