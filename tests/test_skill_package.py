"""Structural validation tests for SKILL.md, links, and bilingual demo regression checks."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import yaml

from memo_docx.compile import compile_memo
from memo_docx.models import CompileOptions
from memo_docx.ooxml import parse_xml_bytes, wq

REPO_ROOT = Path(__file__).resolve().parent.parent
MD_LINK_RE = re.compile(r"\[[^\]]+\]\(([^)#]+)(?:#[^)]*)?\)")
HTML_ASSET_RE = re.compile(r"""(?:src|srcset)=["']([^"']+?)["']""")


def test_skill_frontmatter_size_and_links() -> None:
    skill_md = REPO_ROOT / "SKILL.md"
    raw = skill_md.read_text(encoding="utf-8")
    assert len(raw.encode("utf-8")) < 24_000

    match = re.match(r"^---\r?\n(.*?)\r?\n---\r?\n", raw, flags=re.DOTALL)
    assert match is not None, "SKILL.md must begin with YAML frontmatter"
    fm = yaml.safe_load(match.group(1))
    assert fm["name"] == "memo-docx"
    assert isinstance(fm["description"], str) and len(fm["description"]) > 40

    docs_to_check = [
        skill_md,
        REPO_ROOT / "README.md",
        REPO_ROOT / "README.zh-CN.md",
        REPO_ROOT / "examples" / "README.md",
        *sorted((REPO_ROOT / "references").glob("*.md")),
    ]
    for doc_path in docs_to_check:
        text = doc_path.read_text(encoding="utf-8")
        targets = [*MD_LINK_RE.findall(text), *HTML_ASSET_RE.findall(text)]
        for raw_target in targets:
            if raw_target.startswith(("http://", "https://", "mailto:", "data:")):
                continue
            clean_target = raw_target.split("?", 1)[0].strip()
            if not clean_target:
                continue
            resolved = (doc_path.parent / clean_target).resolve()
            assert resolved.exists(), f"Broken link {raw_target!r} in {doc_path.relative_to(REPO_ROOT)}"


def test_chinese_caption_dedup_localized_note_and_prepopulated_toc(tmp_path: Path) -> None:
    zh_dir = REPO_ROOT / "demo-compendium" / "zh-macro-factor"
    out_docx = tmp_path / "zh_monograph.docx"
    res = compile_memo(
        CompileOptions(
            input_md=zh_dir / "memo.md",
            output_docx=out_docx,
            preset="monograph",
            bibliography=zh_dir / "references.bib",
            csl="zh-gbt7714",
            include_toc=True,
            verify_hashes_manifest=zh_dir / "hashes.json",
        )
    )
    assert res["qa"]["passed"] is True

    with zipfile.ZipFile(out_docx, "r") as zf:
        doc_root = parse_xml_bytes(zf.read("word/document.xml"))

    para_texts = [
        "".join(t.text or "" for t in p.findall(f".//{wq('t')}"))
        for p in doc_root.findall(f".//{wq('p')}")
    ]
    joined = "\n".join(para_texts)
    assert "表 1：合成三状态宏观择时样本绩效与仓位暴露汇总" in joined
    assert "表 1： 1：" not in joined
    assert "注：本表全部数值为合成示范数据" in joined
    assert "Note: 本表" not in joined
    assert "Right-click and select Update Field" not in joined

    toc_paras = [
        "".join(t.text or "" for t in p.findall(f".//{wq('t')}"))
        for p in doc_root.findall(f".//{wq('p')}")
        if (ps := p.find(f"{wq('pPr')}/{wq('pStyle')}")) is not None
        and (ps.get(wq("val")) or "").startswith("TOC")
        and (ps.get(wq("val")) or "") != "TOCHeading"
    ]
    assert any("1. 研究边界与因果对齐算子" in line for line in toc_paras)
    assert any("1.1 因果滚动缩尾标准化" in line for line in toc_paras)
