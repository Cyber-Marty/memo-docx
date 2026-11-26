"""Behavioral tests for CSV data binding, Pandoc/texmath/CSL compilation, and OOXML post-processing."""

from __future__ import annotations

import hashlib
import json
import subprocess
import zipfile
from pathlib import Path

import pytest
import yaml
from PIL import Image

from memo_docx.compile import compile_memo
from memo_docx.databind import resolve_data_directives, verify_hash_manifest
from memo_docx.models import CompileOptions, cm_to_dxa
from memo_docx.ooxml import is_equation_layout_table, mq, parse_xml_bytes, wq
from memo_docx.pandoc_runner import (
    PANDOC_INPUT_FORMAT,
    get_pandoc_binary,
    latex_to_omml_element,
    resolve_csl_path,
)
from memo_docx.presets import FILTERS_DIR, get_reference_docx_path, load_contract


def _extract_docx_xml(docx_path: Path, member: str) -> object:
    with zipfile.ZipFile(docx_path, "r") as zf:
        return parse_xml_bytes(zf.read(member))


def _all_text(root) -> str:
    return "".join(t.text or "" for t in root.findall(f".//{wq('t')}"))


def _field_instructions_and_cached(root) -> list[tuple[str, str]]:
    """Extract (instr, cached_text) pairs from complex Word fields in document order (including multi-paragraph fields like TOC)."""
    fields: list[tuple[str, str]] = []
    state: str | None = None
    instr_parts: list[str] = []
    val_parts: list[str] = []
    for run in root.findall(f".//{wq('r')}"):
        fc = run.find(wq("fldChar"))
        if fc is not None:
            ftype = fc.get(wq("fldCharType"))
            if ftype == "begin":
                state = "instr"
                instr_parts = []
                val_parts = []
            elif ftype == "separate" and state == "instr":
                state = "val"
            elif ftype == "end" and state is not None:
                fields.append(("".join(instr_parts).strip(), "".join(val_parts)))
                state = None
            continue
        if state == "instr":
            for it in run.findall(wq("instrText")):
                instr_parts.append(it.text or "")
        elif state == "val":
            for t in run.findall(wq("t")):
                val_parts.append(t.text or "")
    return fields


def _direct_rpr_override_ratio(doc_root) -> float:
    """Fraction of body (non-table) runs carrying direct font/size/color/shading overrides."""
    body = doc_root.find(wq("body"))
    override_tags = {wq("rFonts"), wq("sz"), wq("szCs"), wq("color"), wq("shd")}
    total = 0
    overridden = 0
    for el in body:
        if el.tag != wq("p"):
            continue
        for run in el.findall(wq("r")):
            total += 1
            rpr = run.find(wq("rPr"))
            if rpr is not None and any(ch.tag in override_tags for ch in rpr):
                overridden += 1
    return 0.0 if total == 0 else overridden / total


def test_databind_csv_table_and_inline_directives_and_hash_manifest(tmp_path: Path) -> None:
    data_dir = tmp_path / "data"
    data_dir.mkdir()
    csv_path = data_dir / "summary.csv"
    csv_path.write_text(
        "model,split,count,score1,score2,score3,delta_num,pass_rate,delta_pct,raw_pct\n"
        "baseline,test,1024,1.24,3.1416,0.1234,-0.45,0.856,0.0234,85.6\n"
        "proposed,test,1024,2.56,4.5000,0.9876,0.75,0.9345,-0.0125,93.45\n"
        "baseline,dev,512,1.10,2.0000,0.1000,0.00,0.800,0.0000,80.0\n",
        encoding="utf-8",
    )

    digest = hashlib.sha256(csv_path.read_bytes()).hexdigest()
    json_manifest = tmp_path / "hashes.json"
    json_manifest.write_text(json.dumps({"data/summary.csv": digest[:16]}), encoding="utf-8")
    verified = verify_hash_manifest(json_manifest, tmp_path)
    assert verified["data/summary.csv"] == digest

    yaml_manifest = tmp_path / "hashes.yaml"
    yaml_manifest.write_text(yaml.safe_dump({"data/summary.csv": digest}), encoding="utf-8")
    assert verify_hash_manifest(yaml_manifest, tmp_path)["data/summary.csv"] == digest

    bad_manifest = tmp_path / "bad.json"
    bad_manifest.write_text(json.dumps({"data/summary.csv": "deadbeef"}), encoding="utf-8")
    with pytest.raises(ValueError, match="SHA-256 mismatch"):
        verify_hash_manifest(bad_manifest, tmp_path)

    missing_manifest = tmp_path / "missing.json"
    missing_manifest.write_text(json.dumps({"data/absent.csv": digest}), encoding="utf-8")
    with pytest.raises(FileNotFoundError):
        verify_hash_manifest(missing_manifest, tmp_path)

    md = (
        "Baseline pass rate is {{csv:data/summary.csv:model=baseline:pass_rate:pct1}}, "
        "proposed delta is {{csv:data/summary.csv:1:delta_pct:signed_pct2}}, "
        "and raw pct is {{csv:data/summary.csv:1:raw_pct:pct_raw2}}.\n\n"
        "```csv-table\n"
        "source: data/summary.csv\n"
        "where:\n"
        "  split: test\n"
        "columns: [model, count, score1, score2, score3, delta_num, pass_rate, delta_pct, raw_pct]\n"
        "headers: [Model, N, S1, S2, S3, Delta, Pass, Gain, RawPct]\n"
        "formats:\n"
        "  model: raw\n"
        "  count: int\n"
        "  score1: num1\n"
        "  score2: num2\n"
        "  score3: num3\n"
        "  delta_num: signed_num2\n"
        "  pass_rate: pct2\n"
        "  delta_pct: signed_pct2\n"
        "  raw_pct: pct_raw2\n"
        "caption: Test-split benchmark summary\n"
        "label: bench\n"
        "note: Evaluated over N={{csv:data/summary.csv:0:count:int}} examples.\n"
        "```\n\n"
        "Also rounded pct0: {{csv:data/summary.csv:0:pass_rate:pct0}}.\n\n"
        "```python\n"
        "# Literal untouched: {{csv:data/summary.csv:0:count:int}}\n"
        "```\n"
    )
    resolved = resolve_data_directives(md, tmp_path)

    assert "Baseline pass rate is 85.6%" in resolved
    assert "proposed delta is -1.25%" in resolved
    assert "raw pct is 93.45%" in resolved
    assert "rounded pct0: 86%" in resolved
    assert "| baseline | 1024 | 1.2 | 3.14 | 0.123 | -0.45 | 85.60% | +2.34% | 85.60% |" in resolved
    assert "| proposed | 1024 | 2.6 | 4.50 | 0.988 | +0.75 | 93.45% | -1.25% | 93.45% |" in resolved
    assert "512" not in resolved  # filtered out by where: split=test
    assert ": Test-split benchmark summary {#tbl:bench}" in resolved
    assert '::: {custom-style="TableNote"}\n**Note**: Evaluated over N=1024 examples.\n:::' in resolved
    assert "# Literal untouched: {{csv:data/summary.csv:0:count:int}}" in resolved


def test_compile_memo_rejects_tampered_hash_manifest(tmp_path: Path) -> None:
    csv_file = tmp_path / "metrics.csv"
    csv_file.write_text("k,v\na,1.0\n", encoding="utf-8")
    manifest = tmp_path / "manifest.json"
    manifest.write_text(json.dumps({"metrics.csv": "0" * 64}), encoding="utf-8")
    md_file = tmp_path / "doc.md"
    md_file.write_text("# Title\n\nVal: {{csv:metrics.csv:0:v:num1}}\n", encoding="utf-8")

    out_docx = tmp_path / "out.docx"
    with pytest.raises(ValueError, match="SHA-256 mismatch"):
        compile_memo(
            CompileOptions(
                input_md=md_file,
                output_docx=out_docx,
                verify_hashes_manifest=manifest,
            )
        )
    assert not out_docx.exists()


@pytest.mark.parametrize("preset_name", ["monograph", "brief"])
def test_full_compile_pipeline_monograph_and_brief(tmp_path: Path, preset_name: str) -> None:
    contract = load_contract(preset_name)
    data_dir = tmp_path / "data"
    data_dir.mkdir()
    csv_path = data_dir / "results.csv"
    csv_path.write_text(
        "method,acc,gain\n"
        "Baseline,0.812,0.000\n"
        "Ours,0.924,0.112\n",
        encoding="utf-8",
    )
    img_path = tmp_path / "arch.png"
    Image.new("RGB", (320, 180), color=(240, 240, 240)).save(img_path)

    manifest = tmp_path / "hashes.json"
    manifest.write_text(
        json.dumps({"data/results.csv": hashlib.sha256(csv_path.read_bytes()).hexdigest()}),
        encoding="utf-8",
    )

    md_text = """---
title: Single-Source Academic Memorandum
subtitle: Verification of Mode 1 Compilation
---

::: {.memo-meta}
Author: Research Group | Date: 2026-11-26
:::

::: {.abstract}
We verify @eq:energy, @eq:sum, @tbl:results, @tbl:zh_cmp, and @fig:arch with `verbatim_code` and **bold** plus *italic* text.
:::

# Methodology

Inline math $x_i + \\alpha$ appears alongside [ref:eq:energy] and @tbl:results.

$$
E = m c^2
$$ {#eq:energy}

## Formulation

::: {#eq:sum}
$$
\\sum_{i=1}^{n} \\frac{w_i}{Z} = 1
$$
:::

### Experimental Setup

Accuracy reached {{csv:data/results.csv:method=Ours:acc:pct1}} (gain {{csv:data/results.csv:method=Ours:gain:signed_pct2}}).

```csv-table
source: data/results.csv
columns: [method, acc, gain]
headers: [Method, Accuracy, Gain]
formats:
  method: raw
  acc: pct1
  gain: signed_pct2
caption: Main evaluation metrics
label: results
note: All runs averaged over 3 seeds.
```

| 模型 | 得分 |
| --- | --- |
| 基线 | 81.2 |
| 本文方法 | 92.4 |

: 表 中文指标对比 {#tbl:zh_cmp}

![System pipeline overview](arch.png){#fig:arch}

![图 中文系统框图](arch.png){#fig:zh_fig}
"""
    input_md = tmp_path / "memo.md"
    input_md.write_text(md_text, encoding="utf-8")
    resolved_md_path = tmp_path / "resolved.md"
    out_docx = tmp_path / f"memo_{preset_name}.docx"

    summary = compile_memo(
        CompileOptions(
            input_md=input_md,
            output_docx=out_docx,
            preset=preset_name,
            header_title="Custom Academic Header",
            include_toc=True,
            toc_depth=3,
            emit_resolved_md=resolved_md_path,
            verify_hashes_manifest=manifest,
        )
    )

    assert out_docx.is_file()
    assert resolved_md_path.is_file()
    assert "92.4%" in resolved_md_path.read_text(encoding="utf-8")
    assert summary["preset"] == preset_name
    assert summary["toc"] is True
    counts = summary["counts"]
    assert counts["equations"] == 2
    assert counts["tables"] == 2
    assert counts["figures"] == 2
    assert counts["cross_refs"] == 7
    assert counts["toc_inserted"] == 1

    doc = _extract_docx_xml(out_docx, "word/document.xml")
    styles = _extract_docx_xml(out_docx, "word/styles.xml")
    settings = _extract_docx_xml(out_docx, "word/settings.xml")
    body = doc.find(wq("body"))

    # 1. Real Heading1/2/3 outline levels and style usage
    style_map = {st.get(wq("styleId")): st for st in styles.findall(wq("style"))}
    for sid, expected_lvl in (("Heading1", "0"), ("Heading2", "1"), ("Heading3", "2")):
        ol = style_map[sid].find(f"{wq('pPr')}/{wq('outlineLvl')}")
        assert ol is not None and ol.get(wq("val")) == expected_lvl

    used_pstyles = {
        ps.get(wq("val"))
        for ps in body.findall(f".//{wq('pPr')}/{wq('pStyle')}")
        if ps.get(wq("val"))
    }
    assert {"Title", "Subtitle", "MemoMeta", "Abstract", "Heading1", "Heading2", "Heading3", "TableCaption", "ImageCaption", "TableNote"}.issubset(used_pstyles)

    # 2. Low direct-formatting ratio, preserving semantic bold/italic/VerbatimChar
    assert _direct_rpr_override_ratio(doc) <= contract.max_direct_rpr_ratio
    assert doc.find(f".//{wq('rPr')}/{wq('b')}") is not None
    assert doc.find(f".//{wq('rPr')}/{wq('i')}") is not None
    assert any(
        rs.get(wq("val")) == "VerbatimChar" for rs in doc.findall(f".//{wq('rPr')}/{wq('rStyle')}")
    )

    # 3. No leftover sentinel markers, no broken colon bookmark names
    full_text = _all_text(doc)
    assert "[[MEMO_" not in full_text
    assert "{#eq:" not in full_text
    assert "{#tbl:" not in full_text
    assert "{#fig:" not in full_text

    bm_names = [bm.get(wq("name")) for bm in doc.findall(f".//{wq('bookmarkStart')}")]
    assert {"eq_energy", "eq_sum", "tbl_results", "tbl_zh_cmp", "fig_arch", "fig_zh_fig"}.issubset(set(bm_names))
    assert not any(name and ":" in name for name in bm_names)

    # 4. Booktabs rules & Equation layout tables
    all_tables = body.findall(f".//{wq('tbl')}")
    eq_tables = [t for t in all_tables if is_equation_layout_table(t)]
    data_tables = [t for t in all_tables if not is_equation_layout_table(t)]
    assert len(eq_tables) == 2
    assert len(data_tables) == 2

    expected_width_dxa = cm_to_dxa(16.2)
    for dtbl in data_tables:
        grid_sum = sum(int(gc.get(wq("w"))) for gc in dtbl.findall(f"{wq('tblGrid')}/{wq('gridCol')}"))
        assert grid_sum == expected_width_dxa
        assert len(dtbl.findall(f".//{wq('shd')}")) == 0
        rows = dtbl.findall(wq("tr"))
        assert rows[0].find(f"{wq('trPr')}/{wq('tblHeader')}") is not None
        for r_idx, row in enumerate(rows):
            assert row.find(f"{wq('trPr')}/{wq('cantSplit')}") is not None
            for tc in row.findall(wq("tc")):
                bdrs = tc.find(f"{wq('tcPr')}/{wq('tcBorders')}")
                assert bdrs.find(wq("left")).get(wq("val")) == "nil"
                assert bdrs.find(wq("right")).get(wq("val")) == "nil"
                if r_idx == 0:
                    assert bdrs.find(wq("top")).get(wq("sz")) == "12"
                    assert bdrs.find(wq("bottom")).get(wq("sz")) == "6"
                elif r_idx == len(rows) - 1:
                    assert bdrs.find(wq("bottom")).get(wq("sz")) == "12"

    expected_eq_right = cm_to_dxa(contract.equation_num_width_cm)
    for etbl in eq_tables:
        gcs = [int(gc.get(wq("w"))) for gc in etbl.findall(f"{wq('tblGrid')}/{wq('gridCol')}")]
        assert len(gcs) == 2
        assert sum(gcs) == expected_width_dxa
        assert gcs[1] == expected_eq_right
        assert etbl.find(f"{wq('tr')}/{wq('trPr')}/{wq('cantSplit')}") is not None

    # 5. Native OMML normalization
    omaths = doc.findall(f".//{mq('oMath')}")
    omath_paras = doc.findall(f".//{mq('oMathPara')}")
    assert len(omaths) >= 3
    assert len(omath_paras) == 2
    for omp in omath_paras:
        parent_p = omp.getparent()
        sp = parent_p.find(f"{wq('pPr')}/{wq('spacing')}")
        assert sp is not None and sp.get(wq("line")) == "240"
    for mr in doc.findall(f".//{mq('r')}"):
        rf = mr.find(f"{wq('rPr')}/{wq('rFonts')}")
        assert rf is not None and rf.get(wq("ascii")) == contract.fonts.math
    for slot_tag in ("e", "sub", "sup", "num", "den"):
        for slot in doc.findall(f".//{mq(slot_tag)}"):
            assert len(slot) > 0
    math_text = "".join(mt.text or "" for mt in doc.findall(f".//{mq('t')}"))
    assert "\\frac" not in math_text and "\\sum" not in math_text and "\\alpha" not in math_text
    assert "\\frac" not in full_text and "\\sum" not in full_text

    # 6. Computed fields (SEQ, REF, TOC) + updateFields
    fields = _field_instructions_and_cached(doc)
    field_dict = [(instr, val) for instr, val in fields]
    assert (r"SEQ Equation \* ARABIC", "1") in field_dict
    assert (r"SEQ Equation \* ARABIC", "2") in field_dict
    assert (r"SEQ Table \* ARABIC", "1") in field_dict
    assert (r"SEQ Table \* ARABIC", "2") in field_dict
    assert (r"SEQ Figure \* ARABIC", "1") in field_dict
    assert (r"SEQ Figure \* ARABIC", "2") in field_dict
    assert (r"REF eq_energy \h", "Eq. (1)") in field_dict
    assert (r"REF eq_sum \h", "Eq. (2)") in field_dict
    assert (r"REF tbl_results \h", "Table 1") in field_dict
    assert (r"REF tbl_zh_cmp \h", "表 2") in field_dict
    assert (r"REF fig_arch \h", "Figure 1") in field_dict
    assert any(instr == 'TOC \\o "1-3" \\h \\z \\u' for instr, _ in fields)

    upd = settings.find(wq("updateFields"))
    assert upd is not None and upd.get(wq("val")) == "true"

    # 7. Running header & monochrome sweep
    with zipfile.ZipFile(out_docx, "r") as zf:
        header_names = [n for n in zf.namelist() if n.startswith("word/header") and n.endswith(".xml")]
        assert header_names
        header_texts = [_all_text(parse_xml_bytes(zf.read(hn))) for hn in header_names]
        assert any("Custom Academic Header" in ht for ht in header_texts)
        for part_name in ["word/document.xml", "word/styles.xml", *header_names]:
            part_root = parse_xml_bytes(zf.read(part_name))
            assert len(part_root.findall(f".//{wq('shd')}")) == 0
            for col in part_root.findall(f".//{wq('color')}"):
                assert col.get(wq("val")) == "000000"


@pytest.mark.parametrize(
    "csl_alias,expected_citation_substr,expected_bib_substr",
    [
        ("en-numeric", "[1]", "[1]"),
        ("en-author-date", "(Smith & Jones, 2024)", "Smith, A., & Jones, B. (2024)"),
        ("zh-gbt7714", "[1]", "面向科研文档的结构化排版研究[J]. 软件学报, 2025, 36(4): 1201-1215."),
    ],
)
def test_all_three_csl_styles_and_crossrefs_without_citeproc_warnings(
    tmp_path: Path,
    csl_alias: str,
    expected_citation_substr: str,
    expected_bib_substr: str,
) -> None:
    bib_path = tmp_path / "refs.bib"
    bib_path.write_text(
        "@article{smith2024,\n"
        "  author = {Smith, Alice and Jones, Bob},\n"
        "  title = {Deterministic Academic Compilation},\n"
        "  journal = {Journal of Document Engineering},\n"
        "  year = {2024},\n"
        "  volume = {14},\n"
        "  number = {2},\n"
        "  pages = {101-118}\n"
        "}\n\n"
        "@article{zhang2025,\n"
        "  author = {张伟 and 李娜},\n"
        "  title = {面向科研文档的结构化排版研究},\n"
        "  journal = {软件学报},\n"
        "  year = {2025},\n"
        "  volume = {36},\n"
        "  number = {4},\n"
        "  pages = {1201-1215}\n"
        "}\n",
        encoding="utf-8",
    )

    md_text = (
        "# Background\n\n"
        "Prior work [@smith2024] and [@zhang2025] informs @eq:law and @tbl:metrics.\n\n"
        "$$\n"
        "y = a x + b\n"
        "$$ {#eq:law}\n\n"
        "| Metric | Value |\n"
        "| --- | --- |\n"
        "| F1 | 0.91 |\n\n"
        ": Evaluation summary {#tbl:metrics}\n\n"
        "# References\n"
    )
    input_md = tmp_path / "paper.md"
    input_md.write_text(md_text, encoding="utf-8")

    # Verify directly with Pandoc that running academic.lua before --citeproc emits ZERO warnings.
    csl_path = resolve_csl_path(csl_alias)
    assert csl_path is not None and csl_path.is_file()
    raw_probe = tmp_path / f"probe_{csl_alias}.docx"
    proc = subprocess.run(
        [
            get_pandoc_binary(),
            f"--from={PANDOC_INPUT_FORMAT}",
            "--to=docx",
            f"--reference-doc={get_reference_docx_path('monograph')}",
            f"--lua-filter={FILTERS_DIR / 'academic.lua'}",
            "--citeproc",
            f"--bibliography={bib_path}",
            f"--csl={csl_path}",
            "-o",
            str(raw_probe),
            str(input_md),
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=False,
    )
    assert proc.returncode == 0, proc.stderr
    assert "not found" not in proc.stderr.lower()
    assert proc.stderr.strip() == ""

    out_docx = tmp_path / f"compiled_{csl_alias}.docx"
    summary = compile_memo(
        CompileOptions(
            input_md=input_md,
            output_docx=out_docx,
            preset="monograph",
            bibliography=bib_path,
            csl=csl_alias,
        )
    )
    assert summary["csl"] == str(csl_path)

    doc = _extract_docx_xml(out_docx, "word/document.xml")
    text = _all_text(doc)
    assert expected_citation_substr in text
    assert expected_bib_substr in text
    assert "eq:law?" not in text
    assert "tbl:metrics?" not in text

    fields = _field_instructions_and_cached(doc)
    assert (r"REF eq_law \h", "Eq. (1)") in fields
    assert (r"REF tbl_metrics \h", "Table 1") in fields

    bib_paras = [
        p
        for p in doc.findall(f".//{wq('p')}")
        if (ps := p.find(f"{wq('pPr')}/{wq('pStyle')}")) is not None
        and ps.get(wq("val")) == "Bibliography"
    ]
    assert len(bib_paras) == 2


def test_latex_to_omml_element_complex_expressions_and_cache_isolation() -> None:
    frac = latex_to_omml_element(r"\frac{a+b}{c+d}", display=False)
    assert frac.tag == mq("oMath")
    assert frac.find(f".//{mq('f')}/{mq('num')}") is not None
    assert frac.find(f".//{mq('f')}/{mq('den')}") is not None

    summation = latex_to_omml_element(r"\sum_{i=1}^{n} x_i^2", display=False)
    assert summation.tag == mq("oMath")
    assert summation.find(f".//{mq('nary')}") is not None
    assert summation.find(f".//{mq('sSubSup')}") is not None

    power = latex_to_omml_element(r"E = m c^2", display=False)
    assert power.find(f".//{mq('sSup')}") is not None

    sub = latex_to_omml_element(r"x_{i,j}", display=False)
    assert sub.find(f".//{mq('sSub')}") is not None

    greek = latex_to_omml_element(r"\alpha + \beta = \gamma", display=False)
    greek_text = "".join(t.text or "" for t in greek.findall(f".//{mq('t')}"))
    assert "α" in greek_text and "β" in greek_text and "γ" in greek_text
    assert "\\" not in greek_text

    cases = latex_to_omml_element(
        r"f(x) = \begin{cases} x^2 & x \ge 0 \\ -x & x < 0 \end{cases}",
        display=True,
    )
    assert cases.tag == mq("oMathPara")
    assert cases.find(f".//{mq('oMath')}") is not None
    cases_text = "".join(t.text or "" for t in cases.findall(f".//{mq('t')}"))
    assert "≥" in cases_text and "\\begin" not in cases_text

    # Mutating returned element must not corrupt subsequent cached lookups.
    first = latex_to_omml_element(r"\frac{1}{2}", display=False)
    first.clear()
    second = latex_to_omml_element(r"\frac{1}{2}", display=False)
    assert second.find(f".//{mq('f')}") is not None


def test_get_pandoc_binary_prefers_pandoc_3_over_legacy_2(monkeypatch: pytest.MonkeyPatch) -> None:
    from memo_docx import pandoc_runner

    monkeypatch.delenv("MEMO_DOCX_PANDOC", raising=False)
    monkeypatch.setattr(
        pandoc_runner,
        "_candidate_pandoc_binaries",
        lambda: ["/usr/bin/pandoc", "/opt/venv/pypandoc/pandoc"],
    )
    monkeypatch.setattr(
        pandoc_runner,
        "_pandoc_version_tuple",
        lambda path: (2, 17) if path == "/usr/bin/pandoc" else (3, 9),
    )
    assert pandoc_runner.get_pandoc_binary() == "/opt/venv/pypandoc/pandoc"
