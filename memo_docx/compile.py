"""End-to-end Mode 1 compilation pipeline from Markdown + CSV + BibTeX to academic .docx."""

from __future__ import annotations

import os
import tempfile
from pathlib import Path

from memo_docx.databind import resolve_data_directives, verify_hash_manifest
from memo_docx.models import CompileOptions
from memo_docx.pandoc_runner import resolve_csl_path, run_pandoc_to_docx
from memo_docx.postprocess import postprocess_compiled_docx
from memo_docx.presets import (
    FILTERS_DIR,
    build_reference_docx,
    get_reference_docx_path,
    load_contract,
)
from memo_docx.qa import QaValidationError, validate_docx


def compile_memo(options: CompileOptions) -> dict[str, object]:
    """Compile a Markdown source with CSV bindings and citations into an academic .docx."""
    if not options.input_md.is_file():
        raise FileNotFoundError(f"Input Markdown file not found: {options.input_md}")

    base_dir = options.input_md.parent.resolve()
    allowed_files: set[Path] | None = None
    if options.verify_hashes_manifest is not None:
        verified = verify_hash_manifest(options.verify_hashes_manifest, base_dir)
        allowed_files = {(base_dir / rel).resolve() for rel in verified}

    raw_md = options.input_md.read_text(encoding="utf-8")
    resolved_md = resolve_data_directives(raw_md, base_dir, allowed_files=allowed_files)

    if options.emit_resolved_md is not None:
        options.emit_resolved_md.parent.mkdir(parents=True, exist_ok=True)
        options.emit_resolved_md.write_text(resolved_md, encoding="utf-8")

    contract = load_contract(options.preset, options.contract_path)
    csl_path = resolve_csl_path(options.csl)
    lua_filter = FILTERS_DIR / "academic.lua"

    resource_paths: list[Path] = [base_dir]
    cwd = Path.cwd().resolve()
    if cwd != base_dir:
        resource_paths.append(cwd)

    options.output_docx.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_out_name = tempfile.mkstemp(
        prefix=".memo_compile_",
        suffix=".docx",
        dir=str(options.output_docx.parent),
    )
    os.close(fd)
    tmp_out = Path(tmp_out_name)

    try:
        with tempfile.TemporaryDirectory(prefix="memo_ref_build_") as ref_tmp_dir:
            if options.reference_docx is not None:
                if not options.reference_docx.is_file():
                    raise FileNotFoundError(f"Reference docx not found: {options.reference_docx}")
                ref_docx = options.reference_docx
            elif options.contract_path is not None or options.header_title is not None:
                ref_docx = Path(ref_tmp_dir) / f"{contract.name}.docx"
                build_reference_docx(
                    contract,
                    ref_docx,
                    header_title=options.header_title or "Technical Research Memorandum",
                )
            else:
                ref_docx = get_reference_docx_path(options.preset)

            run_pandoc_to_docx(
                resolved_md,
                tmp_out,
                reference_docx=ref_docx,
                lua_filter=lua_filter,
                bibliography=options.bibliography,
                csl_path=csl_path,
                resource_paths=resource_paths,
            )

        counts = postprocess_compiled_docx(
            tmp_out,
            contract,
            header_title=options.header_title,
            include_toc=options.include_toc,
            toc_depth=options.toc_depth,
        )

        qa_dict: dict[str, object] | None = None
        if options.run_qa:
            qa_report = validate_docx(tmp_out, contract, target_label=str(options.output_docx))
            qa_dict = qa_report.to_dict()
            if not qa_report.passed:
                raise QaValidationError(qa_report)

        os.replace(tmp_out, options.output_docx)
    finally:
        if tmp_out.exists():
            tmp_out.unlink(missing_ok=True)

    return {
        "output_docx": str(options.output_docx),
        "preset": contract.name,
        "counts": counts,
        "csl": str(csl_path) if csl_path is not None else None,
        "toc": options.include_toc,
        "qa": qa_dict,
    }
