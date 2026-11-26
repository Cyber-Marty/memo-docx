"""Behavioral tests for every declarative Schematron-style QA rule in memo_docx.qa."""

from __future__ import annotations

import zipfile
from pathlib import Path
from typing import Callable

from lxml import etree

from memo_docx.models import QaSeverity, StyleContract
from memo_docx.ooxml import (
    M_NS,
    PKG_REL_NS,
    W_NS,
    apply_booktabs_to_table,
    build_complex_field_runs,
    mq,
    normalize_display_math_spacing,
    normalize_omath_element,
    pack_docx_atomic,
    parse_xml_bytes,
    serialize_xml,
    unpacked_docx,
    wq,
)
from memo_docx.presets import build_reference_docx, load_contract
from memo_docx.qa import QA_RULES, validate_docx

EXPECTED_RULE_IDS = {
    "OPC_XML_WELLFORMED",
    "OPC_RELS_INTEGRITY",
    "STYLE_REAL_HEADINGS",
    "STYLE_DIRECT_FMT_RATIO",
    "MONOCHROME_ZERO_SHD",
    "MONOCHROME_ALL_BLACK",
    "OMML_ZERO_EMPTY_NODES",
    "OMML_ZERO_RAW_BACKSLASH",
    "TEXT_ZERO_STRAY_MARKDOWN",
    "OMML_DISPLAY_SPACING",
    "BOOKTABS_RULES",
    "BOOKTABS_WIDTH_EXACT",
    "FIELDS_UPDATE_ON_OPEN",
    "FIELDS_NO_ERROR_STRINGS",
    "LOSSLESS_PRESERVATION",
}


def _mutate_docx_xml(
    src_docx: Path,
    dst_docx: Path,
    part_path: str,
    mutator: Callable[[etree._Element], None],
) -> Path:
    with unpacked_docx(src_docx) as staging:
        xml_file = staging / part_path
        root = parse_xml_bytes(xml_file.read_bytes())
        mutator(root)
        xml_file.write_bytes(serialize_xml(root))
        pack_docx_atomic(staging, dst_docx)
    return dst_docx


def _mutate_docx_staging(
    src_docx: Path,
    dst_docx: Path,
    mutator: Callable[[Path], None],
) -> Path:
    with unpacked_docx(src_docx) as staging:
        mutator(staging)
        pack_docx_atomic(staging, dst_docx)
    return dst_docx


def _mk_para(text: str, style_id: str | None = None) -> etree._Element:
    p = etree.Element(wq("p"))
    if style_id is not None:
        ppr = etree.SubElement(p, wq("pPr"))
        ps = etree.SubElement(ppr, wq("pStyle"))
        ps.set(wq("val"), style_id)
    r = etree.SubElement(p, wq("r"))
    t = etree.SubElement(r, wq("t"))
    t.text = text
    return p


def _mk_simple_table(rows_data: list[list[str]]) -> etree._Element:
    tbl = etree.Element(wq("tbl"))
    for row_vals in rows_data:
        tr = etree.SubElement(tbl, wq("tr"))
        for val in row_vals:
            tc = etree.SubElement(tr, wq("tc"))
            tc.append(_mk_para(val))
    return tbl


def _mk_display_math_para(var_text: str = "x", sub_text: str = "i") -> etree._Element:
    p = etree.Element(wq("p"))
    omp = etree.SubElement(p, mq("oMathPara"))
    om = etree.SubElement(omp, mq("oMath"))
    ssub = etree.SubElement(om, mq("sSub"))
    e = etree.SubElement(ssub, mq("e"))
    mr1 = etree.SubElement(e, mq("r"))
    mt1 = etree.SubElement(mr1, mq("t"))
    mt1.text = var_text
    sub = etree.SubElement(ssub, mq("sub"))
    mr2 = etree.SubElement(sub, mq("r"))
    mt2 = etree.SubElement(mr2, mq("t"))
    mt2.text = sub_text
    return p


def _build_compliant_docx(tmp_path: Path, contract: StyleContract, name: str = "compliant.docx") -> Path:
    base = tmp_path / f"_base_{name}"
    out = tmp_path / name
    build_reference_docx(contract, base, header_title="Compliant Memo")

    def _populate(doc_root: etree._Element) -> None:
        body = doc_root.find(wq("body"))
        assert body is not None
        sect_pr = body.find(wq("sectPr"))
        for child in list(body):
            if child is not sect_pr:
                body.remove(child)

        nodes: list[etree._Element] = [
            _mk_para("1. Executive Summary", "Heading1"),
            _mk_para("Revenue grew from $100 to $200, reaching $4.5M with p < 0.01 (0.42**).", "Normal"),
            _mk_para("1.1 Methodology", "Heading2"),
            _mk_para("Models use clean styles and monochrome typography.", "Normal"),
        ]

        code_p = _mk_para("raw_md = '**not_flagged** and $\\alpha$'", "SourceCode")
        nodes.append(code_p)

        math_p = _mk_display_math_para("x", "t")
        for om in math_p.findall(f".//{mq('oMath')}"):
            normalize_omath_element(om, contract.fonts, color_hex=contract.text_color_hex)
        nodes.append(math_p)

        tbl = _mk_simple_table([["Metric", "Value"], ["Latency", "12.4"], ["Throughput", "98.6"]])
        apply_booktabs_to_table(tbl, contract)
        nodes.append(tbl)

        for node in nodes:
            if sect_pr is not None:
                sect_pr.addprevious(node)
            else:
                body.append(node)

        normalize_display_math_spacing(doc_root)

    return _mutate_docx_xml(base, out, "word/document.xml", _populate)


def test_qa_rule_registry_contains_all_15_rules() -> None:
    rule_ids = {r.rule_id for r in QA_RULES}
    assert len(QA_RULES) == 15
    assert rule_ids == EXPECTED_RULE_IDS


def test_compliant_fixture_passes_with_zero_findings(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    docx_path = _build_compliant_docx(tmp_path, contract)
    report = validate_docx(docx_path, contract, strict=True)
    assert report.passed is True, report.to_json()
    assert report.findings == []
    assert report.stats["errors"] == 0
    assert report.stats["warnings"] == 0
    assert report.stats["headings"] == 2
    assert report.stats["data_tables"] == 1
    assert report.stats["equations"] == 1


def test_rule_opc_xml_wellformed(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    good = _build_compliant_docx(tmp_path, contract)
    bad = _mutate_docx_staging(
        good,
        tmp_path / "bad_xml.docx",
        lambda st: (st / "word" / "document.xml").write_bytes(b"<w:document><unclosed>"),
    )
    report = validate_docx(bad, contract)
    assert report.passed is False
    assert any(f.rule_id == "OPC_XML_WELLFORMED" and f.location == "word/document.xml" for f in report.findings)


def test_rule_opc_rels_integrity(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    good = _build_compliant_docx(tmp_path, contract)

    def _add_dangling_rel(root: etree._Element) -> None:
        rel = etree.SubElement(root, f"{{{PKG_REL_NS}}}Relationship")
        rel.set("Id", "rIdMissing99")
        rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
        rel.set("Target", "media/does_not_exist.png")

    bad = _mutate_docx_xml(good, tmp_path / "bad_rels.docx", "word/_rels/document.xml.rels", _add_dangling_rel)
    report = validate_docx(bad, contract)
    assert report.passed is False
    assert any(f.rule_id == "OPC_RELS_INTEGRITY" for f in report.findings)


def test_rule_style_real_headings_flags_fake_bold_normal(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    good = _build_compliant_docx(tmp_path, contract)

    def _inject_fake_heading(doc_root: etree._Element) -> None:
        body = doc_root.find(wq("body"))
        assert body is not None
        p = etree.Element(wq("p"))
        r = etree.SubElement(p, wq("r"))
        rpr = etree.SubElement(r, wq("rPr"))
        etree.SubElement(rpr, wq("b"))
        sz = etree.SubElement(rpr, wq("sz"))
        sz.set(wq("val"), "28")
        t = etree.SubElement(r, wq("t"))
        t.text = "2. Fake Section Heading"
        body.insert(0, p)

    bad = _mutate_docx_xml(good, tmp_path / "fake_heading.docx", "word/document.xml", _inject_fake_heading)
    report = validate_docx(bad, contract)
    assert report.passed is False
    assert any(
        f.rule_id == "STYLE_REAL_HEADINGS" and f.severity == QaSeverity.ERROR for f in report.findings
    )


def test_rule_style_real_headings_flags_missing_outline_lvl(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    good = _build_compliant_docx(tmp_path, contract)

    def _strip_outline(styles_root: etree._Element) -> None:
        for st in styles_root.findall(wq("style")):
            if st.get(wq("styleId")) == "Heading1":
                ppr = st.find(wq("pPr"))
                if ppr is not None:
                    for ol in list(ppr.findall(wq("outlineLvl"))):
                        ppr.remove(ol)

    bad = _mutate_docx_xml(good, tmp_path / "no_outline.docx", "word/styles.xml", _strip_outline)
    report = validate_docx(bad, contract)
    assert report.passed is False
    assert any(
        f.rule_id == "STYLE_REAL_HEADINGS" and f.location == "word/styles.xml" for f in report.findings
    )


def test_rule_style_real_headings_warns_on_long_headingless_doc(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    base = tmp_path / "base_long.docx"
    build_reference_docx(contract, base)

    def _fill_body(doc_root: etree._Element) -> None:
        body = doc_root.find(wq("body"))
        assert body is not None
        sect_pr = body.find(wq("sectPr"))
        for i in range(9):
            p = _mk_para(f"Body paragraph {i + 1} with normal academic prose.", "Normal")
            if sect_pr is not None:
                sect_pr.addprevious(p)
            else:
                body.append(p)

    doc_path = _mutate_docx_xml(base, tmp_path / "long_no_headings.docx", "word/document.xml", _fill_body)
    non_strict = validate_docx(doc_path, contract, strict=False)
    assert non_strict.passed is True
    assert any(
        f.rule_id == "STYLE_REAL_HEADINGS" and f.severity == QaSeverity.WARNING for f in non_strict.findings
    )

    strict_rep = validate_docx(doc_path, contract, strict=True)
    assert strict_rep.passed is False


def test_rule_style_direct_fmt_ratio(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    good = _build_compliant_docx(tmp_path, contract)

    def _add_direct_overrides(doc_root: etree._Element) -> None:
        body = doc_root.find(wq("body"))
        assert body is not None
        sect_pr = body.find(wq("sectPr"))
        for idx in range(5):
            p = etree.Element(wq("p"))
            r = etree.SubElement(p, wq("r"))
            rpr = etree.SubElement(r, wq("rPr"))
            sz = etree.SubElement(rpr, wq("sz"))
            sz.set(wq("val"), "21")
            t = etree.SubElement(r, wq("t"))
            t.text = f"Directly formatted body paragraph {idx}"
            if sect_pr is not None:
                sect_pr.addprevious(p)

    bad = _mutate_docx_xml(good, tmp_path / "direct_fmt.docx", "word/document.xml", _add_direct_overrides)
    report = validate_docx(bad, contract)
    assert report.passed is False
    assert any(f.rule_id == "STYLE_DIRECT_FMT_RATIO" for f in report.findings)
    assert float(report.stats["direct_rpr_ratio"]) > contract.max_direct_rpr_ratio


def test_rule_monochrome_zero_shd(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    good = _build_compliant_docx(tmp_path, contract)

    def _inject_shd(doc_root: etree._Element) -> None:
        p = doc_root.find(f".//{wq('p')}")
        assert p is not None
        ppr = p.find(wq("pPr"))
        if ppr is None:
            ppr = etree.Element(wq("pPr"))
            p.insert(0, ppr)
        shd = etree.SubElement(ppr, wq("shd"))
        shd.set(wq("val"), "clear")
        shd.set(wq("fill"), "D9E2F3")

    bad = _mutate_docx_xml(good, tmp_path / "has_shd.docx", "word/document.xml", _inject_shd)
    report = validate_docx(bad, contract)
    assert report.passed is False
    assert any(f.rule_id == "MONOCHROME_ZERO_SHD" for f in report.findings)


def test_rule_monochrome_all_black(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    good = _build_compliant_docx(tmp_path, contract)

    def _inject_blue_text(doc_root: etree._Element) -> None:
        r = doc_root.find(f".//{wq('r')}")
        assert r is not None
        rpr = etree.Element(wq("rPr"))
        col = etree.SubElement(rpr, wq("color"))
        col.set(wq("val"), "2F5496")
        r.insert(0, rpr)

    bad = _mutate_docx_xml(good, tmp_path / "blue_text.docx", "word/document.xml", _inject_blue_text)
    report = validate_docx(bad, contract)
    assert report.passed is False
    assert any(f.rule_id == "MONOCHROME_ALL_BLACK" for f in report.findings)

    non_mono = StyleContract.from_dict({**contract.to_dict(), "monochrome": False})
    relaxed = validate_docx(bad, non_mono)
    assert not any(f.rule_id == "MONOCHROME_ALL_BLACK" for f in relaxed.findings)


def test_rule_omml_zero_empty_nodes(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    good = _build_compliant_docx(tmp_path, contract)

    def _add_empty_slot(doc_root: etree._Element) -> None:
        body = doc_root.find(wq("body"))
        assert body is not None
        p = etree.Element(wq("p"))
        om = etree.SubElement(p, mq("oMath"))
        frac = etree.SubElement(om, mq("f"))
        etree.SubElement(frac, mq("num"))
        den = etree.SubElement(frac, mq("den"))
        mr = etree.SubElement(den, mq("r"))
        mt = etree.SubElement(mr, mq("t"))
        mt.text = "2"
        body.insert(0, p)

    bad = _mutate_docx_xml(good, tmp_path / "empty_omml.docx", "word/document.xml", _add_empty_slot)
    report = validate_docx(bad, contract)
    assert report.passed is False
    assert any(f.rule_id == "OMML_ZERO_EMPTY_NODES" for f in report.findings)


def test_rule_omml_zero_raw_backslash(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    good = _build_compliant_docx(tmp_path, contract)

    def _inject_raw_latex(doc_root: etree._Element) -> None:
        mt = doc_root.find(f".//{mq('t')}")
        assert mt is not None
        mt.text = r"\alpha + \beta"

    bad = _mutate_docx_xml(good, tmp_path / "raw_backslash.docx", "word/document.xml", _inject_raw_latex)
    report = validate_docx(bad, contract)
    assert report.passed is False
    assert any(f.rule_id == "OMML_ZERO_RAW_BACKSLASH" for f in report.findings)


def test_rule_text_zero_stray_markdown_catches_md_and_allows_currency(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    good = _build_compliant_docx(tmp_path, contract)

    for label, text in (
        ("bold", "This has **unparsed bold** markers."),
        ("display_math", "Equation $$E = mc^2$$ left unparsed."),
        ("inline_math", r"Inline $\alpha_i + \beta$ left unparsed."),
    ):
        def _inject(doc_root: etree._Element, payload: str = text) -> None:
            body = doc_root.find(wq("body"))
            assert body is not None
            body.insert(1, _mk_para(payload, "Normal"))

        bad = _mutate_docx_xml(good, tmp_path / f"stray_{label}.docx", "word/document.xml", _inject)
        report = validate_docx(bad, contract)
        assert report.passed is False, f"Expected failure for {label}"
        assert any(f.rule_id == "TEXT_ZERO_STRAY_MARKDOWN" for f in report.findings), f"Missing rule for {label}"


def test_rule_omml_display_spacing(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    good = _build_compliant_docx(tmp_path, contract)

    def _break_spacing(doc_root: etree._Element) -> None:
        omp = doc_root.find(f".//{mq('oMathPara')}")
        assert omp is not None
        p = omp.getparent()
        assert p is not None
        sp = p.find(f"{wq('pPr')}/{wq('spacing')}")
        assert sp is not None
        sp.set(wq("line"), "360")

    bad = _mutate_docx_xml(good, tmp_path / "bad_math_spacing.docx", "word/document.xml", _break_spacing)
    report = validate_docx(bad, contract)
    assert report.passed is False
    assert any(f.rule_id == "OMML_DISPLAY_SPACING" for f in report.findings)


def test_rule_booktabs_rules(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    good = _build_compliant_docx(tmp_path, contract)

    def _add_vertical_border(doc_root: etree._Element) -> None:
        tbl = doc_root.find(f".//{wq('tbl')}")
        assert tbl is not None
        bdrs = tbl.find(f"{wq('tblPr')}/{wq('tblBorders')}")
        assert bdrs is not None
        inside_v = bdrs.find(wq("insideV"))
        assert inside_v is not None
        inside_v.set(wq("val"), "single")
        inside_v.set(wq("sz"), "4")
        inside_v.set(wq("color"), "000000")

    bad = _mutate_docx_xml(good, tmp_path / "bad_booktabs.docx", "word/document.xml", _add_vertical_border)
    report = validate_docx(bad, contract)
    assert report.passed is False
    assert any(f.rule_id == "BOOKTABS_RULES" for f in report.findings)


def test_rule_booktabs_width_exact(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    good = _build_compliant_docx(tmp_path, contract)

    def _shrink_grid(doc_root: etree._Element) -> None:
        gc = doc_root.find(f".//{wq('tbl')}/{wq('tblGrid')}/{wq('gridCol')}")
        assert gc is not None
        gc.set(wq("w"), "1200")

    bad = _mutate_docx_xml(good, tmp_path / "bad_tbl_width.docx", "word/document.xml", _shrink_grid)
    report = validate_docx(bad, contract)
    assert report.passed is False
    assert any(f.rule_id == "BOOKTABS_WIDTH_EXACT" for f in report.findings)


def test_rule_fields_update_on_open(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    good = _build_compliant_docx(tmp_path, contract)

    def _remove_update_fields(settings_root: etree._Element) -> None:
        for upd in list(settings_root.findall(wq("updateFields"))):
            settings_root.remove(upd)

    bad = _mutate_docx_xml(good, tmp_path / "no_update_fields.docx", "word/settings.xml", _remove_update_fields)
    report = validate_docx(bad, contract)
    assert report.passed is False
    assert any(f.rule_id == "FIELDS_UPDATE_ON_OPEN" for f in report.findings)


def test_rule_fields_no_error_strings(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    good = _build_compliant_docx(tmp_path, contract)

    def _inject_field_error(doc_root: etree._Element) -> None:
        body = doc_root.find(wq("body"))
        assert body is not None
        p = etree.Element(wq("p"))
        for r in build_complex_field_runs("REF broken", cached_text="Error! Reference source not found."):
            p.append(r)
        body.insert(1, p)

    bad = _mutate_docx_xml(good, tmp_path / "field_error.docx", "word/document.xml", _inject_field_error)
    report = validate_docx(bad, contract)
    assert report.passed is False
    assert any(f.rule_id == "FIELDS_NO_ERROR_STRINGS" for f in report.findings)


def test_rule_lossless_preservation(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    good = _build_compliant_docx(tmp_path, contract, name="base_lossless.docx")

    def _add_comments_media_and_tracked_changes(staging: Path) -> None:
        comments = etree.Element(wq("comments"), nsmap={"w": W_NS, "m": M_NS})
        c1 = etree.SubElement(comments, wq("comment"))
        c1.set(wq("id"), "0")
        c1.set(wq("author"), "Reviewer")
        c1.append(_mk_para("Keep this comment."))
        (staging / "word" / "comments.xml").write_bytes(serialize_xml(comments))

        media_dir = staging / "word" / "media"
        media_dir.mkdir(parents=True, exist_ok=True)
        (media_dir / "fig1.png").write_bytes(b"\x89PNG\r\n\x1a\nfake")

        doc_file = staging / "word" / "document.xml"
        doc_root = parse_xml_bytes(doc_file.read_bytes())
        p = doc_root.find(f".//{wq('p')}")
        assert p is not None
        ins = etree.SubElement(p, wq("ins"))
        ins.set(wq("id"), "1")
        ins.set(wq("author"), "Author")
        r = etree.SubElement(ins, wq("r"))
        t = etree.SubElement(r, wq("t"))
        t.text = " tracked addition"
        doc_file.write_bytes(serialize_xml(doc_root))

    original = _mutate_docx_staging(good, tmp_path / "original.docx", _add_comments_media_and_tracked_changes)

    preserved_report = validate_docx(original, contract, original_docx=original)
    assert preserved_report.passed is True, preserved_report.to_json()

    dropped_report = validate_docx(good, contract, original_docx=original)
    assert dropped_report.passed is False
    loss_findings = [f for f in dropped_report.findings if f.rule_id == "LOSSLESS_PRESERVATION"]
    assert len(loss_findings) == 3
    locations = {f.location for f in loss_findings}
    assert locations == {"word/comments.xml", "word/media/", "word/document.xml"}


def test_opc_zip_has_no_unclosed_handles(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    good = _build_compliant_docx(tmp_path, contract)
    with zipfile.ZipFile(good, "r") as zf:
        assert "word/document.xml" in zf.namelist()
