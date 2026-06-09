#!/usr/bin/env python
"""启动 Web 界面"""
import sys
from pathlib import Path

import uvicorn

_project_root = Path(__file__).resolve().parent
_vendor_dir = _project_root / ".vendor"
if _vendor_dir.exists() and str(_vendor_dir) not in sys.path:
    sys.path.append(str(_vendor_dir))

if __name__ == "__main__":
    uvicorn.run("web.app:app", host="127.0.0.1", port=8000, reload=True)
