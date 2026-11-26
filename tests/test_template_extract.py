"""Behavioral tests for template extraction (StyleContract JSON + clean reference .docx)."""

from __future__ import annotations

import hashlib
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from lxml import etree

from memo_docx.models import StyleContract
from memo_docx.ooxml import (
    mq,
    parse_xml_bytes,
    set_p_border,
    set_p_spacing,
    set_rfonts,
    set_run_props,
    sweep_monochrome_part,
    wq,
)
from memo_docx.presets import PRESETS_DIR, load_contract
from memo_docx.template_extract import extract_template


def _build_custom_exemplar_docx(path: Path, *, monochrome: bool = True) -> None:
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.59)
    sec.page_height = Cm(27.94)
    sec.top_margin = Cm(2.5)
    sec.bottom_margin = Cm(2.5)
    sec.left_margin = Cm(3.0)
    sec.right_margin = Cm(2.8)
    sec.header_distance = Cm(1.4)
    sec.footer_distance = Cm(1.3)
    sec.different_first_page_header_footer = True

    hp = sec.header.paragraphs[0]
    hr = hp.add_run("Custom Corporate Research Memo")
    hr.font.size = Pt(8.0)

    # Configure styles cleanly
    normal = doc.styles["Normal"]
    normal_rpr = normal._element.get_or_add_rPr()
    set_rfonts(normal_rpr, "Georgia", "黑体")
    sz = normal_rpr.find(wq("sz"))
    if sz is None:
        sz = etree.SubElement(normal_rpr, wq("sz"))
    sz.set(wq("val"), "22")  # 11.0 pt
    col = normal_rpr.find(wq("color"))
    if col is None:
        col = etree.SubElement(normal_rpr, wq("color"))
    col.set(wq("val"), "000000")
    set_p_spacing(normal._element.get_or_add_pPr(), before_pt=0.0, after_pt=6.0, line_multiple=1.3)

    for style_name, size_pt, before_pt, after_pt, bdr_sz in (
        ("Heading 1", 16.0, 14.0, 6.0, 8),
        ("Heading 2", 13.0, 10.0, 4.0, None),
        ("Heading 3", 11.5, 8.0, 3.0, None),
    ):
        st = doc.styles[style_name]
        st_rpr = st._element.get_or_add_rPr()
        set_rfonts(st_rpr, "Georgia", "黑体")
        st_sz = st_rpr.find(wq("sz"))
        if st_sz is None:
            st_sz = etree.SubElement(st_rpr, wq("sz"))
        st_sz.set(wq("val"), str(int(size_pt * 2)))
        if st_rpr.find(wq("b")) is None:
            etree.SubElement(st_rpr, wq("b"))
        st_col = st_rpr.find(wq("color"))
        if st_col is None:
            st_col = etree.SubElement(st_rpr, wq("color"))
        st_col.set(wq("val"), "000000" if monochrome else "1F4E79")
        st_ppr = st._element.get_or_add_pPr()
        set_p_spacing(st_ppr, before_pt=before_pt, after_pt=after_pt, line_multiple=1.15)
        if bdr_sz is not None:
            set_p_border(st_ppr, "bottom", bdr_sz, "000000")

    if monochrome:
        sweep_monochrome_part(doc.styles.element, "000000")

    # Add body prose, an OMML formula with custom math font, and a Booktabs table
    doc.add_heading("1. Overview", level=1)
    p = doc.add_paragraph("Sample prose paragraph that should be stripped from reference doc.")
    if not monochrome:
        r = p.add_run(" Colored accent.")
        r.font.color.rgb = RGBColor(0xCC, 0x00, 0x00)

    math_p = doc.add_paragraph()
    om = etree.SubElement(math_p._p, mq("oMath"))
    mr = etree.SubElement(om, mq("r"))
    mr_wrpr = etree.SubElement(mr, wq("rPr"))
    set_rfonts(mr_wrpr, "STIX Two Math", "黑体")
    mt = etree.SubElement(mr, mq("t"))
    mt.text = "x"

    tbl = doc.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "Metric"
    tbl.cell(0, 1).text = "Value"
    tbl.cell(1, 0).text = "Alpha"
    tbl.cell(1, 1).text = "0.05"
    for r_idx, row in enumerate(tbl.rows):
        trpr = row._tr.get_or_add_trPr()
        etree.SubElement(trpr, wq("cantSplit"))
        if r_idx == 0:
            etree.SubElement(trpr, wq("tblHeader"))
        for cell in row.cells:
            tcpr = cell._tc.get_or_add_tcPr()
            bdrs = etree.SubElement(tcpr, wq("tcBorders"))
            for side, sz_val in (
                ("top", "16" if r_idx == 0 else None),
                ("bottom", "8" if r_idx == 0 else "16"),
                ("left", None),
                ("right", None),
            ):
                b = etree.SubElement(bdrs, wq(side))
                if sz_val:
                    b.set(wq("val"), "single")
                    b.set(wq("sz"), sz_val)
                    b.set(wq("color"), "000000")
                else:
                    b.set(wq("val"), "nil")
            for r in cell.paragraphs[0].runs:
                rpr = r._r.get_or_add_rPr()
                set_run_props(rpr, load_contract("monograph").fonts, size_pt=9.0, color_hex="000000")

    doc.save(str(path))


def test_extract_template_from_brief_preset(tmp_path: Path) -> None:
    brief_docx = PRESETS_DIR / "brief.docx"
    expected_brief = load_contract("brief")

    json_path, ref_path = extract_template(brief_docx, tmp_path / "out", name="brief-copy")
    assert json_path == tmp_path / "out" / "brief-copy.json"
    assert ref_path == tmp_path / "out" / "brief-copy.docx"
    assert json_path.exists()
    assert ref_path.exists()

    extracted = StyleContract.from_file(json_path)
    assert extracted.name == "brief-copy"
    assert extracted.monochrome is True
    assert extracted.text_color_hex == "000000"
    assert extracted.page.width_cm == pytest.approx(expected_brief.page.width_cm, abs=0.05)
    assert extracted.page.height_cm == pytest.approx(expected_brief.page.height_cm, abs=0.05)
    assert extracted.page.top_margin_cm == pytest.approx(expected_brief.page.top_margin_cm, abs=0.05)
    assert extracted.page.bottom_margin_cm == pytest.approx(expected_brief.page.bottom_margin_cm, abs=0.05)
    assert extracted.page.left_margin_cm == pytest.approx(expected_brief.page.left_margin_cm, abs=0.05)
    assert extracted.page.right_margin_cm == pytest.approx(expected_brief.page.right_margin_cm, abs=0.05)
    assert extracted.page.header_distance_cm == pytest.approx(expected_brief.page.header_distance_cm, abs=0.05)
    assert extracted.page.footer_distance_cm == pytest.approx(expected_brief.page.footer_distance_cm, abs=0.05)
    assert extracted.page.different_first_page is True
    assert extracted.fonts.latin == "Times New Roman"
    assert extracted.fonts.east_asia == "宋体"
    assert extracted.fonts.math == "Cambria Math"
    assert extracted.body_line_spacing == pytest.approx(expected_brief.body_line_spacing, abs=0.02)
    assert extracted.body_space_after_pt == pytest.approx(expected_brief.body_space_after_pt, abs=0.1)
    assert extracted.h1.size_pt == pytest.approx(10.5, abs=0.1)
    assert extracted.h1.bottom_border_eighth_pt == 6
    assert extracted.h2.size_pt == pytest.approx(9.5, abs=0.1)
    assert extracted.h3.size_pt == pytest.approx(9.0, abs=0.1)

    with zipfile.ZipFile(ref_path, "r") as zf:
        doc_root = parse_xml_bytes(zf.read("word/document.xml"))
        styles_root = parse_xml_bytes(zf.read("word/styles.xml"))
        assert "word/header1.xml" in zf.namelist()
        assert "word/footer1.xml" in zf.namelist()

    body = doc_root.find(wq("body"))
    assert body is not None
    assert [child.tag for child in body] == [wq("sectPr")]
    assert styles_root.find(f"{wq('style')}[@{wq('styleId')}='Heading1']") is not None


def test_extract_template_from_custom_styled_docx(tmp_path: Path) -> None:
    src = tmp_path / "corp_memo.docx"
    _build_custom_exemplar_docx(src, monochrome=True)
    src_hash_before = hashlib.sha256(src.read_bytes()).hexdigest()

    json_path, ref_path = extract_template(src, tmp_path / "extracted")
    assert json_path.name == "corp_memo.json"
    assert ref_path.name == "corp_memo.docx"
    # Source document must never be modified
    assert hashlib.sha256(src.read_bytes()).hexdigest() == src_hash_before

    contract = StyleContract.from_file(json_path)
    assert contract.name == "corp_memo"
    assert contract.monochrome is True
    assert contract.page.width_cm == pytest.approx(21.59, abs=0.05)
    assert contract.page.height_cm == pytest.approx(27.94, abs=0.05)
    assert contract.page.top_margin_cm == pytest.approx(2.5, abs=0.05)
    assert contract.page.left_margin_cm == pytest.approx(3.0, abs=0.05)
    assert contract.page.right_margin_cm == pytest.approx(2.8, abs=0.05)
    assert contract.page.different_first_page is True

    assert contract.fonts.latin == "Georgia"
    assert contract.fonts.east_asia == "黑体"
    assert contract.fonts.math == "STIX Two Math"
    assert contract.body_size_pt == pytest.approx(11.0, abs=0.1)
    assert contract.body_line_spacing == pytest.approx(1.3, abs=0.02)
    assert contract.body_space_after_pt == pytest.approx(6.0, abs=0.1)
    assert contract.header_size_pt == pytest.approx(8.0, abs=0.1)

    assert contract.h1.size_pt == pytest.approx(16.0, abs=0.1)
    assert contract.h1.bottom_border_eighth_pt == 8
    assert contract.h2.size_pt == pytest.approx(13.0, abs=0.1)
    assert contract.h2.bottom_border_eighth_pt is None
    assert contract.h3.size_pt == pytest.approx(11.5, abs=0.1)

    assert contract.booktabs.top_rule_eighth_pt == 16
    assert contract.booktabs.mid_rule_eighth_pt == 8
    assert contract.booktabs.bottom_rule_eighth_pt == 16
    assert contract.booktabs.header_font_pt == pytest.approx(9.0, abs=0.1)
    assert contract.booktabs.body_font_pt == pytest.approx(9.0, abs=0.1)
    assert contract.booktabs.forbid_vertical_rules is True
    assert contract.booktabs.forbid_shading is True
    assert contract.booktabs.repeat_header_row is True
    assert contract.booktabs.cant_split_rows is True

    # Reference .docx must have empty body with sectPr + preserved header and styles.xml
    with zipfile.ZipFile(ref_path, "r") as zf:
        doc_root = parse_xml_bytes(zf.read("word/document.xml"))
        styles_root = parse_xml_bytes(zf.read("word/styles.xml"))
        header_xml = zf.read("word/header1.xml").decode("utf-8")

    body = doc_root.find(wq("body"))
    assert body is not None
    assert [child.tag for child in body] == [wq("sectPr")]
    assert "Custom Corporate Research Memo" in header_xml
    assert styles_root.find(f"{wq('style')}[@{wq('styleId')}='Normal']") is not None


def test_extract_template_detects_non_monochrome_source(tmp_path: Path) -> None:
    src = tmp_path / "colored.docx"
    _build_custom_exemplar_docx(src, monochrome=False)

    json_path, _ = extract_template(src, tmp_path / "out")
    contract = StyleContract.from_file(json_path)
    assert contract.monochrome is False


def test_extract_template_falls_back_when_headings_and_tables_missing(tmp_path: Path) -> None:
    src = tmp_path / "minimal.docx"
    doc = Document()
    doc.add_paragraph("Plain text only.")
    # Strip Heading1-3 styles to verify graceful fallback to defaults
    for st in list(doc.styles.element.findall(wq("style"))):
        if st.get(wq("styleId")) in ("Heading1", "Heading2", "Heading3"):
            doc.styles.element.remove(st)
    doc.save(str(src))

    json_path, ref_path = extract_template(src, tmp_path / "out", name="minimal-tpl")
    contract = StyleContract.from_file(json_path)
    assert contract.name == "minimal-tpl"
    assert contract.h1.size_pt == pytest.approx(13.5)
    assert contract.h2.size_pt == pytest.approx(11.5)
    assert contract.h3.size_pt == pytest.approx(10.5)
    assert contract.booktabs.top_rule_eighth_pt == 12
    assert contract.fonts.math == "Cambria Math"

    with zipfile.ZipFile(ref_path, "r") as zf:
        body = parse_xml_bytes(zf.read("word/document.xml")).find(wq("body"))
    assert body is not None and [child.tag for child in body] == [wq("sectPr")]
