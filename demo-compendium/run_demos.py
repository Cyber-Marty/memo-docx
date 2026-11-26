#!/usr/bin/env python3
"""One-command reproducible runner for the EN and ZH demo compendiums."""

from __future__ import annotations

import argparse
import hashlib
import json
import sys
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from lxml import etree

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from memo_docx.compile import compile_memo
from memo_docx.models import CompileOptions, RemediateOptions
from memo_docx.ooxml import (
    PKG_REL_NS,
    W_NS,
    pack_docx_atomic,
    parse_xml_bytes,
    serialize_xml,
    unpacked_docx,
    wq,
)
from memo_docx.presets import load_contract
from memo_docx.qa import validate_docx
from memo_docx.remediate import remediate_docx
from memo_docx.render import make_before_after_diff, render_and_inspect
from memo_docx.template_extract import extract_template

DEMO_ROOT = Path(__file__).resolve().parent
CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
COMMENTS_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
COMMENTS_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"


def _set_cell_shading(cell, fill_hex: str) -> None:
    tcpr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tcpr.append(shd)


def _set_grid_borders(table, color_hex: str = "4472C4") -> None:
    tblpr = table._tbl.tblPr
    bdrs = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "8")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color_hex)
        bdrs.append(el)
    tblpr.append(bdrs)


def _attach_reviewer_comment(docx_path: Path, author: str, comment_text: str) -> None:
    with unpacked_docx(docx_path) as staging:
        doc_file = staging / "word" / "document.xml"
        doc_root = parse_xml_bytes(doc_file.read_bytes())
        paras = doc_root.findall(f".//{wq('body')}/{wq('p')}")
        if len(paras) >= 2:
            target_p = paras[1]
            c_start = etree.Element(wq("commentRangeStart"))
            c_start.set(wq("id"), "0")
            c_end = etree.Element(wq("commentRangeEnd"))
            c_end.set(wq("id"), "0")
            c_run = etree.Element(wq("r"))
            c_ref = etree.SubElement(c_run, wq("commentReference"))
            c_ref.set(wq("id"), "0")
            ppr = target_p.find(wq("pPr"))
            insert_idx = 1 if ppr is not None else 0
            target_p.insert(insert_idx, c_start)
            target_p.append(c_end)
            target_p.append(c_run)
        doc_file.write_bytes(serialize_xml(doc_root))

        comments_root = etree.Element(f"{{{W_NS}}}comments", nsmap={"w": W_NS})
        c_el = etree.SubElement(comments_root, wq("comment"))
        c_el.set(wq("id"), "0")
        c_el.set(wq("author"), author)
        c_el.set(wq("date"), "2026-11-26T00:00:00Z")
        cp = etree.SubElement(c_el, wq("p"))
        cr = etree.SubElement(cp, wq("r"))
        ct = etree.SubElement(cr, wq("t"))
        ct.text = comment_text
        (staging / "word" / "comments.xml").write_bytes(serialize_xml(comments_root))

        rels_path = staging / "word" / "_rels" / "document.xml.rels"
        rels_root = parse_xml_bytes(rels_path.read_bytes())
        existing_ids = {el.get("Id") for el in rels_root.findall(f"{{{PKG_REL_NS}}}Relationship")}
        next_idx = 1
        while f"rId{next_idx}" in existing_ids:
            next_idx += 1
        rel = etree.SubElement(rels_root, f"{{{PKG_REL_NS}}}Relationship")
        rel.set("Id", f"rId{next_idx}")
        rel.set("Type", COMMENTS_REL_TYPE)
        rel.set("Target", "comments.xml")
        rels_path.write_bytes(serialize_xml(rels_root))

        ct_path = staging / "[Content_Types].xml"
        ct_root = parse_xml_bytes(ct_path.read_bytes())
        override = etree.SubElement(ct_root, f"{{{CONTENT_TYPES_NS}}}Override")
        override.set("PartName", "/word/comments.xml")
        override.set("ContentType", COMMENTS_CONTENT_TYPE)
        ct_path.write_bytes(serialize_xml(ct_root))

        pack_docx_atomic(staging, docx_path)


def build_en_ugly_baseline(output_path: Path) -> None:
    """Create a realistic messy AI-generated English Word draft with raw LaTeX and blue grid tables."""
    doc = Document()

    def _add_styled_p(
        text: str,
        *,
        font: str = "Calibri",
        size: float = 11.0,
        bold: bool = False,
        rgb: tuple[int, int, int] = (0x1F, 0x29, 0x37),
        shading: str | None = None,
    ) -> None:
        p = doc.add_paragraph()
        if shading:
            ppr = p._p.get_or_add_pPr()
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"), shading)
            ppr.append(shd)
        r = p.add_run(text)
        r.bold = bold
        r.font.name = font
        r.font.size = Pt(size)
        r.font.color.rgb = RGBColor(*rgb)

    _add_styled_p(
        "Deterministic Verification Gates for Agentic Document Pipelines",
        font="Arial",
        size=18,
        bold=True,
        rgb=(0x1D, 0x4E, 0xD8),
    )
    _add_styled_p(
        "Summary: Default AI Word outputs break heading navigation, render raw LaTeX like "
        "$G(D; C) = \\prod_{k=1}^{K} \\mathbb{I}[v_k = 0]$ as plain text, and paste loud blue tables. "
        "Cost remains $0.04 per build run.",
        font="Calibri",
        size=11,
        rgb=(0x33, 0x41, 0x55),
        shading="FEF9C3",
    )
    _add_styled_p("1. Problem Formulation", font="Arial", size=14, bold=True, rgb=(0x1E, 0x40, 0xAF))
    _add_styled_p(
        "Teams still review offline memos in Microsoft Word because reviewers rely on inline comments. "
        "Below is the raw unparsed display equation emitted by a naive script:"
    )
    _add_styled_p(
        "$$ \\rho_{\\text{dir}}(D) = \\frac{1}{|\\mathcal{B}(D)|} \\sum_{p \\in \\mathcal{B}(D)} \\mathbb{I}[\\text{direct}(p)] $$",
        font="Courier New",
        size=10,
        rgb=(0x99, 0x1B, 0x1B),
    )
    _add_styled_p("1.1 Synthetic Comparison Table", font="Arial", size=12, bold=True, rgb=(0x25, 0x63, 0xEB))

    tbl = doc.add_table(rows=5, cols=5)
    _set_grid_borders(tbl, "3B82F6")
    headers = ["Pipeline Tier", "Style Pass", "OMML Pass", "Booktabs Pass", "Cost ($)"]
    rows = [
        ["Raw LLM Prompt", "18.0%", "42.0%", "5.0%", "0.03"],
        ["Generic Office Skill", "61.0%", "74.0%", "22.0%", "0.05"],
        ["Compile-Only Pandoc", "92.0%", "96.0%", "34.0%", "0.02"],
        ["memo-docx (Full Gate)", "100.0%", "100.0%", "100.0%", "0.04"],
    ]
    for j, htxt in enumerate(headers):
        cell = tbl.rows[0].cells[j]
        _set_cell_shading(cell, "2563EB")
        run = cell.paragraphs[0].add_run(htxt)
        run.bold = True
        run.font.name = "Arial"
        run.font.size = Pt(10)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for i, rvals in enumerate(rows, start=1):
        fill = "EFF6FF" if i % 2 == 1 else "FFFFFF"
        for j, val in enumerate(rvals):
            cell = tbl.rows[i].cells[j]
            _set_cell_shading(cell, fill)
            run = cell.paragraphs[0].add_run(val)
            run.font.name = "Calibri"
            run.font.size = Pt(10)
            run.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    _attach_reviewer_comment(
        output_path,
        author="LeadReviewer",
        comment_text="Keep this comment intact when remediating headings, math, and Booktabs tables.",
    )


def build_zh_ugly_baseline(output_path: Path) -> None:
    """Create a realistic sloppy Chinese Word draft with mixed fonts, blue grid table, and raw LaTeX."""
    doc = Document()

    def _add_p(text: str, *, size: float = 11.0, bold: bool = False, rgb: tuple[int, int, int] = (0x1F, 0x29, 0x37)) -> None:
        p = doc.add_paragraph()
        r = p.add_run(text)
        r.bold = bold
        r.font.name = "Microsoft YaHei"
        r.font.size = Pt(size)
        r.font.color.rgb = RGBColor(*rgb)

    _add_p("合成宏观状态切换因子的因果对齐与仓位风控说明书（丑草稿版）", size=16, bold=True, rgb=(0x1D, 0x4E, 0xD8))
    _add_p(
        "摘要：普通导出脚本会把公式 $\\mathcal{P}_d(S)(t) = S_{u^*(t)}$ 当成纯文本，并贴出蓝底竖线表格。"
        "单次离线预算低于 $10。",
        size=10.5,
        rgb=(0x33, 0x41, 0x55),
    )
    _add_p("1. 因果滚动缩尾标准化", size=14, bold=True, rgb=(0x1E, 0x40, 0xAF))
    _add_p(
        "$$ \\mathcal{Z}_{W, m}^{\\text{win}}(X_t) = \\frac{\\text{clip}(X_t, q_{0.01}, q_{0.99}) - \\mu(I_t)}{s(I_t)} $$",
        size=10.5,
        rgb=(0x99, 0x1B, 0x1B),
    )
    _add_p("1.1 合成状态回测汇总", size=12, bold=True, rgb=(0x25, 0x63, 0xEB))

    tbl = doc.add_table(rows=4, cols=5)
    _set_grid_borders(tbl, "2563EB")
    headers = ["状态", "样本日数", "年化收益", "夏普比率", "最大回撤"]
    rows = [
        ["R1 扩张共振", "842", "14.8%", "1.321", "-6.4%"],
        ["R2 分化震荡", "916", "6.1%", "0.442", "-10.2%"],
        ["R3 外生压力", "384", "2.9%", "0.408", "-3.8%"],
    ]
    for j, htxt in enumerate(headers):
        cell = tbl.rows[0].cells[j]
        _set_cell_shading(cell, "1E40AF")
        run = cell.paragraphs[0].add_run(htxt)
        run.bold = True
        run.font.size = Pt(9.5)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for i, rvals in enumerate(rows, start=1):
        for j, val in enumerate(rvals):
            cell = tbl.rows[i].cells[j]
            _set_cell_shading(cell, "DBEAFE" if i % 2 == 1 else "FFFFFF")
            run = cell.paragraphs[0].add_run(val)
            run.font.size = Pt(9.5)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    _attach_reviewer_comment(
        output_path,
        author="审校人",
        comment_text="请确保无损重构后这条批注依然完整保留。",
    )


def write_hash_manifest(compendium_dir: Path) -> Path:
    data_dir = compendium_dir / "data"
    manifest: dict[str, str] = {}
    for csv_path in sorted(data_dir.glob("*.csv")):
        rel = csv_path.relative_to(compendium_dir).as_posix()
        manifest[rel] = hashlib.sha256(csv_path.read_bytes()).hexdigest()[:16]
    manifest_path = compendium_dir / "hashes.json"
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return manifest_path


def run_all(out_root: Path, *, render: bool = False, refresh_hashes: bool = False, dpi: int = 150) -> dict[str, object]:
    out_root.mkdir(parents=True, exist_ok=True)
    summary: dict[str, object] = {}

    en_dir = DEMO_ROOT / "en-ml-eval"
    zh_dir = DEMO_ROOT / "zh-macro-factor"

    if refresh_hashes or not (en_dir / "hashes.json").is_file():
        write_hash_manifest(en_dir)
    if refresh_hashes or not (zh_dir / "hashes.json").is_file():
        write_hash_manifest(zh_dir)

    en_out = out_root / "en-ml-eval"
    zh_out = out_root / "zh-macro-factor"
    en_out.mkdir(parents=True, exist_ok=True)
    zh_out.mkdir(parents=True, exist_ok=True)

    en_ugly = en_out / "ugly_baseline.docx"
    zh_ugly = zh_out / "ugly_baseline.docx"
    build_en_ugly_baseline(en_ugly)
    build_zh_ugly_baseline(zh_ugly)

    en_monograph = en_out / "compiled_monograph.docx"
    en_brief = en_out / "compiled_brief.docx"
    en_rem = en_out / "remediated.docx"
    en_redline = en_out / "remediated_redline.docx"

    summary["en_compile_monograph"] = compile_memo(
        CompileOptions(
            input_md=en_dir / "memo.md",
            output_docx=en_monograph,
            preset="monograph",
            bibliography=en_dir / "references.bib",
            csl="en-numeric",
            header_title="Deterministic Verification Gates for Agentic Document Pipelines",
            include_toc=True,
            verify_hashes_manifest=en_dir / "hashes.json",
            emit_resolved_md=en_out / "resolved_memo.md",
        )
    )
    summary["en_compile_brief"] = compile_memo(
        CompileOptions(
            input_md=en_dir / "memo.md",
            output_docx=en_brief,
            preset="brief",
            bibliography=en_dir / "references.bib",
            csl="en-author-date",
            header_title="Verification Gates Brief",
            include_toc=False,
            verify_hashes_manifest=en_dir / "hashes.json",
        )
    )
    summary["en_remediate"] = remediate_docx(
        RemediateOptions(
            input_docx=en_ugly,
            output_docx=en_rem,
            preset="monograph",
        )
    )
    summary["en_remediate_redline"] = remediate_docx(
        RemediateOptions(
            input_docx=en_ugly,
            output_docx=en_redline,
            preset="monograph",
            redline=True,
            author="memo-docx",
        )
    )

    zh_monograph = zh_out / "compiled_monograph.docx"
    zh_brief = zh_out / "compiled_brief.docx"
    zh_rem = zh_out / "remediated.docx"

    summary["zh_compile_monograph"] = compile_memo(
        CompileOptions(
            input_md=zh_dir / "memo.md",
            output_docx=zh_monograph,
            preset="monograph",
            bibliography=zh_dir / "references.bib",
            csl="zh-gbt7714",
            header_title="合成宏观状态切换因子的因果对齐与仓位风控说明书",
            include_toc=True,
            verify_hashes_manifest=zh_dir / "hashes.json",
            emit_resolved_md=zh_out / "resolved_memo.md",
        )
    )
    summary["zh_compile_brief"] = compile_memo(
        CompileOptions(
            input_md=zh_dir / "memo.md",
            output_docx=zh_brief,
            preset="brief",
            bibliography=zh_dir / "references.bib",
            csl="zh-gbt7714",
            header_title="合成宏观因子极简说明书",
            include_toc=False,
            verify_hashes_manifest=zh_dir / "hashes.json",
        )
    )
    summary["zh_remediate"] = remediate_docx(
        RemediateOptions(
            input_docx=zh_ugly,
            output_docx=zh_rem,
            preset="monograph",
        )
    )

    ext_json, ext_ref = extract_template(en_monograph, en_out / "extracted_template", name="roundtrip_monograph")
    summary["extracted_template"] = {"contract_json": str(ext_json), "reference_docx": str(ext_ref)}

    mono_contract = load_contract("monograph")
    for label, path in (("en_monograph_strict", en_monograph), ("zh_monograph_strict", zh_monograph)):
        rep = validate_docx(path, mono_contract, strict=True)
        if not rep.passed:
            raise RuntimeError(f"Strict QA failed for {label}: {rep.to_json()}")

    if render:
        summary["en_diff_remediate"] = make_before_after_diff(
            en_ugly,
            en_rem,
            en_out / "visual_diff_remediate",
            mono_contract,
            dpi=dpi,
            max_pages=2,
        ).to_dict()
        summary["en_diff_compile"] = make_before_after_diff(
            en_ugly,
            en_monograph,
            en_out / "visual_diff_compile",
            mono_contract,
            dpi=dpi,
            max_pages=2,
        ).to_dict()
        summary["zh_render_monograph"] = render_and_inspect(
            zh_monograph,
            zh_out / "visual_monograph",
            mono_contract,
            dpi=dpi,
        ).to_dict()
        summary["zh_diff_remediate"] = make_before_after_diff(
            zh_ugly,
            zh_rem,
            zh_out / "visual_diff_remediate",
            mono_contract,
            dpi=dpi,
            max_pages=2,
        ).to_dict()

    (out_root / "demo_summary.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    return summary


def main() -> int:
    parser = argparse.ArgumentParser(description="Build and verify EN and ZH memo-docx demo compendiums.")
    parser.add_argument("--out-dir", default=str(DEMO_ROOT / "out"), help="Output directory for generated artifacts.")
    parser.add_argument("--render", action="store_true", help="Render PDFs, page PNGs, and Before/After visual diffs.")
    parser.add_argument("--refresh-hashes", action="store_true", help="Recompute hashes.json manifests from CSV inputs.")
    parser.add_argument("--dpi", type=int, default=150)
    args = parser.parse_args()

    summary = run_all(Path(args.out_dir), render=args.render, refresh_hashes=args.refresh_hashes, dpi=args.dpi)
    print(json.dumps({"status": "ok", "keys": sorted(summary.keys())}, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
