"""Unified CLI entry point for memo-docx."""

from __future__ import annotations

import argparse
import importlib.util
import json
import sys
from pathlib import Path
from typing import Any, Sequence

from memo_docx import __version__
from memo_docx.compile import compile_memo
from memo_docx.models import CompileOptions, RemediateOptions
from memo_docx.pandoc_runner import get_pandoc_binary
from memo_docx.presets import (
    BUILTIN_PRESET_NAMES,
    CSL_DIR,
    FILTERS_DIR,
    PRESETS_DIR,
    load_contract,
    rebuild_all_preset_reference_docs,
)
from memo_docx.qa import QaValidationError, validate_docx
from memo_docx.remediate import remediate_docx
from memo_docx.render import (
    find_pdftoppm,
    find_soffice,
    make_before_after_diff,
    render_and_inspect,
)
from memo_docx.template_extract import extract_template


def _emit(payload: dict[str, Any], *, as_json: bool) -> None:
    if as_json:
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        return
    for key, val in payload.items():
        if isinstance(val, (dict, list)):
            print(f"{key}: {json.dumps(val, ensure_ascii=False)}")
        else:
            print(f"{key}: {val}")


def _cmd_compile(args: argparse.Namespace) -> int:
    opts = CompileOptions(
        input_md=Path(args.input),
        output_docx=Path(args.output),
        preset=args.preset,
        contract_path=Path(args.contract) if args.contract else None,
        reference_docx=Path(args.reference_doc) if args.reference_doc else None,
        bibliography=Path(args.bibliography) if args.bibliography else None,
        csl=args.csl,
        header_title=args.header_title,
        include_toc=args.toc,
        toc_depth=args.toc_depth,
        emit_resolved_md=Path(args.emit_md) if args.emit_md else None,
        verify_hashes_manifest=Path(args.verify_hashes) if args.verify_hashes else None,
        run_qa=not args.no_qa,
    )
    result = compile_memo(opts)
    _emit(result, as_json=args.json)
    return 0


def _cmd_remediate(args: argparse.Namespace) -> int:
    opts = RemediateOptions(
        input_docx=Path(args.input),
        output_docx=Path(args.output),
        preset=args.preset,
        contract_path=Path(args.contract) if args.contract else None,
        redline=args.redline,
        author=args.author,
        convert_latex_math=not args.no_latex,
        normalize_tables=not args.no_tables,
        normalize_headings=not args.no_headings,
        enforce_monochrome=not args.no_monochrome,
        run_qa=not args.no_qa,
    )
    result = remediate_docx(opts)
    _emit(result, as_json=args.json)
    return 0


def _cmd_qa(args: argparse.Namespace) -> int:
    contract = load_contract(
        preset=args.preset,
        contract_path=Path(args.contract) if args.contract else None,
    )
    report = validate_docx(
        Path(args.target),
        contract,
        original_docx=Path(args.original) if args.original else None,
        strict=args.strict,
    )
    _emit(report.to_dict(), as_json=args.json)
    return 0 if report.passed else 1


def _cmd_render(args: argparse.Namespace) -> int:
    contract = load_contract(
        preset=args.preset,
        contract_path=Path(args.contract) if args.contract else None,
    )
    report = render_and_inspect(
        Path(args.target),
        Path(args.output),
        contract,
        renderer=args.renderer,
        dpi=args.dpi,
    )
    _emit(report.to_dict(), as_json=args.json)
    return 0


def _cmd_diff_visual(args: argparse.Namespace) -> int:
    contract = load_contract(
        preset=args.preset,
        contract_path=Path(args.contract) if args.contract else None,
    )
    report = make_before_after_diff(
        Path(args.before),
        Path(args.after),
        Path(args.output),
        contract,
        renderer=args.renderer,
        dpi=args.dpi,
        max_pages=args.max_pages,
    )
    _emit(report.to_dict(), as_json=args.json)
    return 0


def _cmd_extract_template(args: argparse.Namespace) -> int:
    contract_path, ref_path = extract_template(
        Path(args.source),
        Path(args.output),
        name=args.name,
    )
    _emit(
        {
            "contract_json": str(contract_path),
            "reference_docx": str(ref_path),
        },
        as_json=args.json,
    )
    return 0


def _cmd_build_presets(args: argparse.Namespace) -> int:
    paths = rebuild_all_preset_reference_docs()
    _emit({"built": [str(p) for p in paths]}, as_json=args.json)
    return 0


def _cmd_doctor(args: argparse.Namespace) -> int:
    pandoc_path: str | None = None
    try:
        pandoc_path = get_pandoc_binary()
    except RuntimeError:
        pandoc_path = None

    soffice = find_soffice()
    pdftoppm = find_pdftoppm()
    has_win32com = sys.platform == "win32" and importlib.util.find_spec("win32com") is not None

    presets_ok = {
        name: (PRESETS_DIR / f"{name}.json").is_file() and (PRESETS_DIR / f"{name}.docx").is_file()
        for name in BUILTIN_PRESET_NAMES
    }
    csl_files = sorted(p.name for p in CSL_DIR.glob("*.csl"))
    lua_ok = (FILTERS_DIR / "academic.lua").is_file()

    payload = {
        "version": __version__,
        "python": sys.version.split()[0],
        "pandoc": pandoc_path,
        "libreoffice": str(soffice) if soffice else None,
        "pdftoppm": str(pdftoppm) if pdftoppm else None,
        "word_com_available": has_win32com,
        "presets": presets_ok,
        "csl_styles": csl_files,
        "lua_filter_present": lua_ok,
        "ready_for_compile": bool(pandoc_path and lua_ok and all(presets_ok.values())),
        "ready_for_visual_ci": bool((soffice or has_win32com) and pdftoppm),
    }
    _emit(payload, as_json=args.json)
    return 0 if payload["ready_for_compile"] else 1


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="memo-docx",
        description="Academic-grade Word (.docx) compiler, lossless OOXML remediator, and visual QA toolchain.",
    )
    parser.add_argument("--version", action="version", version=f"memo-docx {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)

    p_compile = sub.add_parser("compile", help="Compile Markdown + CSV + BibTeX into an academic .docx.")
    p_compile.add_argument("input", help="Input Markdown file.")
    p_compile.add_argument("-o", "--output", required=True, help="Output .docx path.")
    p_compile.add_argument("--preset", default="monograph", choices=BUILTIN_PRESET_NAMES)
    p_compile.add_argument("--contract", help="Custom StyleContract JSON/YAML path.")
    p_compile.add_argument("--reference-doc", help="Custom reference .docx path.")
    p_compile.add_argument("--bibliography", help="BibTeX or CSL-JSON bibliography path.")
    p_compile.add_argument("--csl", help="CSL alias (en-numeric, en-author-date, zh-gbt7714) or .csl file path.")
    p_compile.add_argument("--header-title", help="Running header title for pages 2+.")
    p_compile.add_argument("--toc", action="store_true", help="Insert a Word TOC field after the title/abstract block.")
    p_compile.add_argument("--toc-depth", type=int, default=3)
    p_compile.add_argument("--emit-md", help="Optional path to write the data-resolved Markdown.")
    p_compile.add_argument("--verify-hashes", help="Optional JSON/YAML SHA-256 manifest for frozen inputs.")
    p_compile.add_argument("--no-qa", action="store_true", help="Skip the automatic Schematron QA gate.")
    p_compile.add_argument("--json", action="store_true", help="Emit JSON output.")
    p_compile.set_defaults(func=_cmd_compile)

    p_rem = sub.add_parser("remediate", help="Losslessly remediate an existing .docx to match a StyleContract.")
    p_rem.add_argument("input", help="Existing .docx to remediate.")
    p_rem.add_argument("-o", "--output", required=True, help="Output .docx path.")
    p_rem.add_argument("--preset", default="monograph", choices=BUILTIN_PRESET_NAMES)
    p_rem.add_argument("--contract", help="Custom StyleContract JSON/YAML path.")
    p_rem.add_argument("--redline", action="store_true", help="Emit Word Tracked Changes (w:ins/w:del/*PrChange).")
    p_rem.add_argument("--author", default="memo-docx", help="Author name for --redline revisions.")
    p_rem.add_argument("--no-latex", action="store_true", help="Skip raw LaTeX-to-OMML conversion.")
    p_rem.add_argument("--no-tables", action="store_true", help="Skip Booktabs table normalization.")
    p_rem.add_argument("--no-headings", action="store_true", help="Skip pseudo-heading promotion.")
    p_rem.add_argument("--no-monochrome", action="store_true", help="Skip monochrome color and shading sweep.")
    p_rem.add_argument("--no-qa", action="store_true", help="Skip the automatic Schematron QA gate.")
    p_rem.add_argument("--json", action="store_true", help="Emit JSON output.")
    p_rem.set_defaults(func=_cmd_remediate)

    p_qa = sub.add_parser("qa", help="Run Schematron-style OOXML conformance checks on a .docx.")
    p_qa.add_argument("target", help="Target .docx to validate.")
    p_qa.add_argument("--preset", default="monograph", choices=BUILTIN_PRESET_NAMES)
    p_qa.add_argument("--contract", help="Custom StyleContract JSON/YAML path.")
    p_qa.add_argument("--original", help="Original .docx before remediation to verify lossless preservation.")
    p_qa.add_argument("--strict", action="store_true", help="Treat warnings as failures.")
    p_qa.add_argument("--json", action="store_true", help="Emit JSON output.")
    p_qa.set_defaults(func=_cmd_qa)

    p_ren = sub.add_parser("render", help="Render a .docx to PDF and per-page PNGs and inspect layout margins.")
    p_ren.add_argument("target", help="Target .docx to render.")
    p_ren.add_argument("-o", "--output", required=True, help="Output directory for PDF and page PNGs.")
    p_ren.add_argument("--preset", default="monograph", choices=BUILTIN_PRESET_NAMES)
    p_ren.add_argument("--contract", help="Custom StyleContract JSON/YAML path.")
    p_ren.add_argument("--renderer", default="auto", choices=("auto", "libreoffice", "word-com"))
    p_ren.add_argument("--dpi", type=int, default=150)
    p_ren.add_argument("--json", action="store_true", help="Emit JSON output.")
    p_ren.set_defaults(func=_cmd_render)

    p_diff = sub.add_parser("diff-visual", help="Render two .docx files and generate side-by-side Before/After PNGs.")
    p_diff.add_argument("before", help="Baseline/ugly .docx path.")
    p_diff.add_argument("after", help="Compiled or remediated .docx path.")
    p_diff.add_argument("-o", "--output", required=True, help="Output directory for comparison PNGs.")
    p_diff.add_argument("--preset", default="monograph", choices=BUILTIN_PRESET_NAMES)
    p_diff.add_argument("--contract", help="Custom StyleContract JSON/YAML path.")
    p_diff.add_argument("--renderer", default="auto", choices=("auto", "libreoffice", "word-com"))
    p_diff.add_argument("--dpi", type=int, default=150)
    p_diff.add_argument("--max-pages", type=int, default=4)
    p_diff.add_argument("--json", action="store_true", help="Emit JSON output.")
    p_diff.set_defaults(func=_cmd_diff_visual)

    p_ext = sub.add_parser("extract-template", help="Extract a StyleContract JSON and empty reference.docx from an existing .docx.")
    p_ext.add_argument("source", help="Exemplar .docx path.")
    p_ext.add_argument("-o", "--output", required=True, help="Output directory.")
    p_ext.add_argument("--name", help="Template stem name (defaults to source filename stem).")
    p_ext.add_argument("--json", action="store_true", help="Emit JSON output.")
    p_ext.set_defaults(func=_cmd_extract_template)

    p_bp = sub.add_parser("build-presets", help="Regenerate built-in preset reference .docx files from JSON contracts.")
    p_bp.add_argument("--json", action="store_true", help="Emit JSON output.")
    p_bp.set_defaults(func=_cmd_build_presets)

    p_doc = sub.add_parser("doctor", help="Check local Pandoc, LibreOffice, pdftoppm, Word COM, and asset availability.")
    p_doc.add_argument("--json", action="store_true", help="Emit JSON output.")
    p_doc.set_defaults(func=_cmd_doctor)

    return parser


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        return int(args.func(args))
    except QaValidationError as exc:
        if getattr(args, "json", False):
            print(exc.report.to_json())
        else:
            print(str(exc), file=sys.stderr)
        return 2
    except Exception as exc:
        if getattr(args, "json", False):
            print(json.dumps({"error": str(exc)}, ensure_ascii=False, indent=2), file=sys.stderr)
        else:
            print(f"error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
