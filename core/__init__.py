"""Core package setup."""

import sys
from pathlib import Path

_vendor_dir = Path(__file__).resolve().parent.parent / ".vendor"
if _vendor_dir.exists() and str(_vendor_dir) not in sys.path:
    sys.path.append(str(_vendor_dir))
