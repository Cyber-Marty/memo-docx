#!/usr/bin/env python3
"""Thin skill script entrypoint delegating directly to memo_docx.cli."""

from __future__ import annotations

import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from memo_docx.cli import main  # noqa: E402

if __name__ == "__main__":
    raise SystemExit(main())
