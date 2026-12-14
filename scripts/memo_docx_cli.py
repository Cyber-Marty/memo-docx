#!/usr/bin/env python3

from __future__ import annotations

import shutil
import subprocess
import sys
from pathlib import Path

SKILL_OR_REPO_ROOT = Path(__file__).resolve().parent.parent
if (SKILL_OR_REPO_ROOT / "memo_docx" / "__init__.py").is_file():
    if str(SKILL_OR_REPO_ROOT) not in sys.path:
        sys.path.insert(0, str(SKILL_OR_REPO_ROOT))


def _delegate() -> int:
    try:
        from memo_docx.cli import main

        return int(main())
    except ModuleNotFoundError as exc:
        for venv_py in (
            SKILL_OR_REPO_ROOT / ".venv" / "Scripts" / "python.exe",
            SKILL_OR_REPO_ROOT / ".venv" / "bin" / "python",
            Path.cwd() / ".venv" / "Scripts" / "python.exe",
            Path.cwd() / ".venv" / "bin" / "python",
        ):
            if venv_py.is_file() and venv_py.resolve() != Path(sys.executable).resolve():
                proc = subprocess.run([str(venv_py), "-m", "memo_docx", *sys.argv[1:]], check=False)
                return proc.returncode

        cli_bin = shutil.which("memo-docx")
        if cli_bin:
            proc = subprocess.run([cli_bin, *sys.argv[1:]], check=False)
            return proc.returncode

        print(
            f"error: {exc}. Install memo-docx once with 'pip install memo-docx' or 'uv tool install memo-docx'.",
            file=sys.stderr,
        )
        return 1


if __name__ == "__main__":
    raise SystemExit(_delegate())
