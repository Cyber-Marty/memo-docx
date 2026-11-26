"""Pandoc invocation, built-in CSL resolution, and LaTeX-to-OMML conversion via texmath."""

from __future__ import annotations

import functools
import os
import shutil
import subprocess
import tempfile
import zipfile
from collections.abc import Sequence
from pathlib import Path

from lxml import etree

from memo_docx.ooxml import mq, parse_xml_bytes
from memo_docx.presets import CSL_DIR

PANDOC_INPUT_FORMAT = (
    "markdown+tex_math_dollars+raw_attribute+fenced_divs+bracketed_spans+pipe_tables+table_captions"
)

CSL_ALIASES: dict[str, Path] = {
    "en-numeric": CSL_DIR / "memo-numeric-en.csl",
    "en-author-date": CSL_DIR / "memo-author-date-en.csl",
    "zh-gbt7714": CSL_DIR / "memo-gbt7714-numeric.csl",
}


def get_pandoc_binary() -> str:
    """Return the path to an executable pandoc binary from PATH or pypandoc."""
    found = shutil.which("pandoc")
    if found:
        return found
    import pypandoc

    pandoc_path = pypandoc.get_pandoc_path()
    if pandoc_path:
        resolved = shutil.which(pandoc_path)
        if resolved:
            return resolved
        if Path(pandoc_path).exists():
            return pandoc_path
    raise FileNotFoundError("Could not locate a Pandoc executable via PATH or pypandoc.")


def resolve_csl_path(csl: str | Path | None) -> Path | None:
    """Resolve a built-in CSL alias or explicit CSL file path and verify it exists."""
    if csl is None:
        return None
    if isinstance(csl, str) and csl in CSL_ALIASES:
        target = CSL_ALIASES[csl]
    else:
        target = Path(csl)
    if not target.is_file():
        raise FileNotFoundError(f"CSL stylesheet not found: {target}")
    return target.resolve()


@functools.lru_cache(maxsize=512)
def _latex_to_omml_bytes(latex: str, display: bool) -> bytes:
    expr = latex.strip()
    if not expr:
        raise ValueError("LaTeX math expression cannot be empty.")

    md_source = f"$$\n{expr}\n$$\n" if display else f"${expr}$\n"
    pandoc = get_pandoc_binary()
    with tempfile.TemporaryDirectory(prefix="memo_omml_") as tmp_dir:
        out_docx = Path(tmp_dir) / "math.docx"
        proc = subprocess.run(
            [pandoc, "--from=markdown+tex_math_dollars", "--to=docx", "-o", str(out_docx)],
            input=md_source.encode("utf-8"),
            capture_output=True,
            check=False,
        )
        if proc.returncode != 0:
            stderr = proc.stderr.decode("utf-8", errors="replace")
            raise RuntimeError(f"Pandoc texmath conversion failed (exit {proc.returncode}): {stderr}")

        with zipfile.ZipFile(out_docx, "r") as zf:
            doc_root = parse_xml_bytes(zf.read("word/document.xml"))

    if display:
        node = doc_root.find(f".//{mq('oMathPara')}")
        if node is None:
            inner = doc_root.find(f".//{mq('oMath')}")
            if inner is None:
                raise ValueError(f"Pandoc texmath produced no OMML output for display LaTeX: {latex!r}")
            node = etree.Element(mq("oMathPara"))
            pr = etree.SubElement(node, mq("oMathParaPr"))
            jc = etree.SubElement(pr, mq("jc"))
            jc.set(mq("val"), "center")
            node.append(inner)
    else:
        node = doc_root.find(f".//{mq('oMath')}")
        if node is None:
            raise ValueError(f"Pandoc texmath produced no OMML output for inline LaTeX: {latex!r}")

    return etree.tostring(node, encoding="utf-8")


def latex_to_omml_element(latex: str, *, display: bool = False) -> etree._Element:
    """Convert a LaTeX math string into a fresh Word <m:oMath> or <m:oMathPara> lxml element."""
    return parse_xml_bytes(_latex_to_omml_bytes(latex, display))


def run_pandoc_to_docx(
    md_text: str,
    output_docx: Path,
    *,
    reference_docx: Path,
    lua_filter: Path | None = None,
    bibliography: Path | None = None,
    csl_path: Path | None = None,
    resource_paths: Sequence[Path] = (),
) -> None:
    """Compile Markdown text to .docx using Pandoc with optional Lua filter and citeproc."""
    if not reference_docx.is_file():
        raise FileNotFoundError(f"Reference docx not found: {reference_docx}")
    if lua_filter is not None and not lua_filter.is_file():
        raise FileNotFoundError(f"Lua filter not found: {lua_filter}")
    if bibliography is not None and not bibliography.is_file():
        raise FileNotFoundError(f"Bibliography file not found: {bibliography}")
    if csl_path is not None and not csl_path.is_file():
        raise FileNotFoundError(f"CSL stylesheet not found: {csl_path}")

    output_docx.parent.mkdir(parents=True, exist_ok=True)
    cmd = [
        get_pandoc_binary(),
        f"--from={PANDOC_INPUT_FORMAT}",
        "--to=docx",
        f"--reference-doc={reference_docx}",
    ]
    if lua_filter is not None:
        cmd.append(f"--lua-filter={lua_filter}")
    if bibliography is not None:
        cmd.append("--citeproc")
        cmd.append(f"--bibliography={bibliography}")
        if csl_path is not None:
            cmd.append(f"--csl={csl_path}")
    if resource_paths:
        joined = os.pathsep.join(str(p) for p in resource_paths)
        cmd.append(f"--resource-path={joined}")
    cmd.extend(["-o", str(output_docx)])

    proc = subprocess.run(
        cmd,
        input=md_text.encode("utf-8"),
        capture_output=True,
        check=False,
    )
    if proc.returncode != 0:
        stderr = proc.stderr.decode("utf-8", errors="replace")
        raise RuntimeError(f"Pandoc failed with exit code {proc.returncode}:\n{stderr}")
