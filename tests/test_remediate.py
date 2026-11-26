"""Behavioral tests for lossless OOXML remediation and --redline tracked changes."""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

from docx import Document
from docx.shared import Cm, Pt, RGBColor
from lxml import etree
from PIL import Image

from memo_docx.models import RemediateOptions
from memo_docx.ooxml import (
    PKG_REL_NS,
    mq,
    pack_docx_atomic,
    parse_xml_bytes,
    serialize_xml,
    unpacked_docx,
    wq,
    xmlq,
)
from memo_docx.presets import load_contract
from memo_docx.remediate import find_latex_spans, remediate_docx

_COMMENTS_XML = (
    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    b'<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    b'<w:comment w:id="1" w:author="Editor" w:date="2026-01-01T12:00:00Z">'
    b"<w:p><w:r><w:t>Please double-check this figure.</w:t></w:r></w:p>"
    b"</w:comment></w:comments>"
)


def _make_sample_png() -> bytes:
    buf = io.BytesIO()
    img = Image.new("RGB", (16, 16), color=(12, 34, 56))
    img.save(buf, format="PNG")
    return buf.getvalue()


def _build_ugly_docx(path: Path) -> tuple[bytes, bytes]:
    """Create a realistic messy .docx with fake headings, math+currency, grid table, comments, media, and an existing revision."""
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.59)
    sec.page_height = Cm(27.94)
    sec.left_margin = Cm(3.0)
    sec.right_margin = Cm(3.0)

    hdr_p = sec.header.paragraphs[0]
    hdr_r = hdr_p.add_run("Draft Colored Header")
    hdr_r.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)

    # 1. Fake Heading 1 (Normal, bold, 14pt, blue Arial)
    h1_p = doc.add_paragraph()
    h1_r = h1_p.add_run("1. Introduction")
    h1_r.bold = True
    h1_r.font.size = Pt(14)
    h1_r.font.name = "Arial"
    h1_r.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)

    # 2. Fake Heading 2 (Normal, bold, 12pt)
    h2_p = doc.add_paragraph()
    h2_r = h2_p.add_run("1.1 Method")
    h2_r.bold = True
    h2_r.font.size = Pt(12)
    h2_r.font.name = "Arial"
    h2_r.font.color.rgb = RGBColor(0x2E, 0x74, 0xB5)

    # 3. Body paragraph with blue Arial, yellow shd+highlight, inline math, currency, semantic italic/superscript
    body_p = doc.add_paragraph()
    r1 = body_p.add_run("Budget rose from $100 to $4.5M (also $1,200 and US$50), while energy obeys ")
    r1.font.name = "Arial"
    r1.font.size = Pt(11)
    r1.font.color.rgb = RGBColor(0x00, 0x55, 0xAA)
    r1_shd = etree.SubElement(r1._r.get_or_add_rPr(), wq("shd"))
    r1_shd.set(wq("val"), "clear")
    r1_shd.set(wq("fill"), "FFFF00")
    r1_hl = etree.SubElement(r1._r.get_or_add_rPr(), wq("highlight"))
    r1_hl.set(wq("val"), "yellow")

    # Split LaTeX across two runs to verify multi-run scanning
    r_math_a = body_p.add_run("$E = ")
    r_math_a.font.name = "Arial"
    r_math_a.font.color.rgb = RGBColor(0x00, 0x55, 0xAA)
    r_math_b = body_p.add_run("mc^2$")
    r_math_b.font.name = "Arial"
    r_math_b.font.color.rgb = RGBColor(0x00, 0x55, 0xAA)

    r_tail = body_p.add_run(" in ")
    r_tail.font.name = "Arial"
    r_it = body_p.add_run("vacuum")
    r_it.italic = True
    r_it.font.color.rgb = RGBColor(0xAA, 0x00, 0x00)
    r_sup = body_p.add_run("2")
    r_sup.font.superscript = True

    # Add a hyperlink with underline to verify w:u preservation
    hl_el = etree.SubElement(body_p._p, wq("hyperlink"))
    hl_r = etree.SubElement(hl_el, wq("r"))
    hl_rpr = etree.SubElement(hl_r, wq("rPr"))
    etree.SubElement(hl_rpr, wq("u")).set(wq("val"), "single")
    etree.SubElement(hl_rpr, wq("color")).set(wq("val"), "0563C1")
    hl_t = etree.SubElement(hl_r, wq("t"))
    hl_t.set(xmlq("space"), "preserve")
    hl_t.text = " ref"

    # 4. Display LaTeX paragraph with double spacing that must become single-spaced oMathPara
    disp_p = doc.add_paragraph()
    disp_r = disp_p.add_run(r"$$\sum_{i=1}^{n} x_i$$")
    disp_r.font.name = "Arial"
    disp_ppr = disp_p._p.get_or_add_pPr()
    disp_sp = etree.SubElement(disp_ppr, wq("spacing"))
    disp_sp.set(wq("line"), "480")
    disp_sp.set(wq("lineRule"), "auto")

    # 5. Paragraph with existing Reviewer tracked insertion (w:id="7") and comment anchors
    rev_p = doc.add_paragraph()
    crs = etree.Element(wq("commentRangeStart"))
    crs.set(wq("id"), "1")
    rev_p._p.append(crs)
    rev_p.add_run("Annotated claim ")
    ins = etree.SubElement(rev_p._p, wq("ins"))
    ins.set(wq("id"), "7")
    ins.set(wq("author"), "Reviewer")
    ins.set(wq("date"), "2026-01-01T00:00:00Z")
    ins_r = etree.SubElement(ins, wq("r"))
    ins_rpr = etree.SubElement(ins_r, wq("rPr"))
    etree.SubElement(ins_rpr, wq("color")).set(wq("val"), "008000")
    ins_t = etree.SubElement(ins_r, wq("t"))
    ins_t.text = "verified text"
    cre = etree.Element(wq("commentRangeEnd"))
    cre.set(wq("id"), "1")
    rev_p._p.append(cre)
    cref_r = etree.SubElement(rev_p._p, wq("r"))
    cref = etree.SubElement(cref_r, wq("commentReference"))
    cref.set(wq("id"), "1")

    # 6. Ugly grid table with vertical borders, blue shading, wrong widths, and numeric column
    tbl = doc.add_table(rows=3, cols=3)
    tbl.style = "Table Grid"
    data = [
        ["Model", "RMSE", "Delta (%)"],
        ["Baseline", "0.412", "-2.5%"],
        ["Proposed", "0.289", "+14.8%"],
    ]
    for r_idx, row_vals in enumerate(data):
        for c_idx, val in enumerate(row_vals):
            cell = tbl.cell(r_idx, c_idx)
            cell.text = val
            tcpr = cell._tc.get_or_add_tcPr()
            tcw = etree.SubElement(tcpr, wq("tcW"))
            tcw.set(wq("w"), "1500")
            tcw.set(wq("type"), "dxa")
            if r_idx == 0:
                shd = etree.SubElement(tcpr, wq("shd"))
                shd.set(wq("val"), "clear")
                shd.set(wq("fill"), "D9E1F2")
            bdrs = etree.SubElement(tcpr, wq("tcBorders"))
            for side in ("top", "bottom", "left", "right"):
                b = etree.SubElement(bdrs, wq(side))
                b.set(wq("val"), "single")
                b.set(wq("sz"), "8")
                b.set(wq("color"), "4472C4")

    # 7. Paragraph with embedded PNG image
    png_bytes = _make_sample_png()
    png_tmp = path.parent / "_fixture_img.png"
    png_tmp.write_bytes(png_bytes)
    img_p = doc.add_paragraph()
    img_p.add_run().add_picture(str(png_tmp), width=Cm(2.0))
    png_tmp.unlink()

    raw_path = path.parent / "_raw_ugly.docx"
    doc.save(str(raw_path))

    # Inject word/comments.xml and rename embedded media to word/media/sample.png
    with unpacked_docx(raw_path) as staging:
        (staging / "word" / "comments.xml").write_bytes(_COMMENTS_XML)

        media_dir = staging / "word" / "media"
        media_dir.mkdir(exist_ok=True)
        old_media = list(media_dir.glob("*"))
        assert len(old_media) == 1
        old_name = old_media[0].name
        sample_png_path = media_dir / "sample.png"
        sample_png_path.write_bytes(png_bytes)
        if old_name != "sample.png":
            old_media[0].unlink()

        rels_path = staging / "word" / "_rels" / "document.xml.rels"
        rels_root = parse_xml_bytes(rels_path.read_bytes())
        max_rid = 0
        for rel in rels_root:
            rid = rel.get("Id") or ""
            if rid.startswith("rId") and rid[3:].isdigit():
                max_rid = max(max_rid, int(rid[3:]))
            if rel.get("Target") == f"media/{old_name}":
                rel.set("Target", "media/sample.png")
        new_rel = etree.SubElement(rels_root, f"{{{PKG_REL_NS}}}Relationship")
        new_rel.set("Id", f"rId{max_rid + 1}")
        new_rel.set(
            "Type",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
        )
        new_rel.set("Target", "comments.xml")
        rels_path.write_bytes(serialize_xml(rels_root))

        ct_path = staging / "[Content_Types].xml"
        ct_root = parse_xml_bytes(ct_path.read_bytes())
        ct_ns = ct_root.nsmap[None]
        ov = etree.SubElement(ct_root, f"{{{ct_ns}}}Override")
        ov.set("PartName", "/word/comments.xml")
        ov.set(
            "ContentType",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
        )
        ct_path.write_bytes(serialize_xml(ct_root))

        pack_docx_atomic(staging, path)

    raw_path.unlink(missing_ok=True)
    return _COMMENTS_XML, png_bytes


def test_find_latex_spans_protects_currency_and_detects_math() -> None:
    text = "Budget was $100, rose to $4.5M ($1,200 to $2,400, US$50), and $E = mc^2$ with $\\alpha + \\beta \\le 1$."
    spans = find_latex_spans(text)
    assert [(s.latex, s.display) for s in spans] == [
        ("E = mc^2", False),
        (r"\alpha + \beta \le 1", False),
    ]

    assert find_latex_spans("Costs $100-$200 and ($300) vs $5.2M.") == []
    assert find_latex_spans(r"Escaped \$x = 1\$ stays text.") == []


def test_remediate_lossless_full_pipeline_and_idempotency(tmp_path: Path) -> None:
    src = tmp_path / "ugly.docx"
    out1 = tmp_path / "remediated_1.docx"
    out2 = tmp_path / "remediated_2.docx"
    expected_comments, expected_png = _build_ugly_docx(src)

    stats1 = remediate_docx(RemediateOptions(input_docx=src, output_docx=out1, preset="monograph"))
    assert stats1["redline"] is False
    assert stats1["headings_promoted"] == 2
    assert stats1["tables_converted"] == 1
    assert stats1["latex_converted"] == 2
    assert stats1["omath_normalized"] == 2
    assert stats1["direct_rpr_cleaned"] > 0
    assert stats1["revisions_added"] == 0

    contract = load_contract("monograph")

    with zipfile.ZipFile(out1, "r") as zf:
        # 1. Lossless preservation of comments, media, drawing, and existing Reviewer tracked change
        assert zf.read("word/comments.xml") == expected_comments
        assert zf.read("word/media/sample.png") == expected_png

        doc_root = parse_xml_bytes(zf.read("word/document.xml"))
        styles_root = parse_xml_bytes(zf.read("word/styles.xml"))
        settings_root = parse_xml_bytes(zf.read("word/settings.xml"))
        header_root = parse_xml_bytes(zf.read("word/header1.xml"))

    assert doc_root.find(f".//{wq('commentRangeStart')}[@{wq('id')}='1']") is not None
    assert doc_root.find(f".//{wq('commentRangeEnd')}[@{wq('id')}='1']") is not None
    assert doc_root.find(f".//{wq('commentReference')}[@{wq('id')}='1']") is not None
    assert doc_root.find(f".//{wq('drawing')}") is not None

    existing_ins = doc_root.find(f".//{wq('ins')}[@{wq('id')}='7']")
    assert existing_ins is not None
    assert existing_ins.get(wq("author")) == "Reviewer"
    assert "".join(existing_ins.itertext()) == "verified text"
    # Existing Reviewer revision subtree must not be mutated by monochrome sweep
    ins_col = existing_ins.find(f".//{wq('color')}")
    assert ins_col is not None and ins_col.get(wq("val")) == "008000"

    # 2. Promoted headings with real outlineLvl in styles.xml and stripped direct overrides
    body = doc_root.find(wq("body"))
    assert body is not None
    body_ps = body.findall(wq("p"))
    assert body_ps[0].find(f"{wq('pPr')}/{wq('pStyle')}").get(wq("val")) == "Heading1"
    assert body_ps[1].find(f"{wq('pPr')}/{wq('pStyle')}").get(wq("val")) == "Heading2"
    for hp in body_ps[:2]:
        assert hp.find(f".//{wq('rFonts')}") is None
        assert hp.find(f".//{wq('sz')}") is None
        assert hp.find(f".//{wq('color')}") is None

    style_map = {st.get(wq("styleId")): st for st in styles_root.findall(wq("style"))}
    assert style_map["Heading1"].find(f"{wq('pPr')}/{wq('outlineLvl')}").get(wq("val")) == "0"
    assert style_map["Heading2"].find(f"{wq('pPr')}/{wq('outlineLvl')}").get(wq("val")) == "1"

    # Body direct formatting stripped while preserving semantic italic, superscript, and hyperlink underline
    prose_p = body_ps[2]
    assert prose_p.find(f".//{wq('shd')}") is None
    assert prose_p.find(f".//{wq('highlight')}") is None
    assert prose_p.find(f".//{wq('r')}/{wq('rPr')}/{wq('rFonts')}") is None
    assert prose_p.find(f".//{wq('r')}/{wq('rPr')}/{wq('i')}") is not None
    assert prose_p.find(f".//{wq('r')}/{wq('rPr')}/{wq('vertAlign')}[@{wq('val')}='superscript']") is not None
    assert prose_p.find(f".//{wq('hyperlink')}/{wq('r')}/{wq('rPr')}/{wq('u')}") is not None

    # 3. Raw LaTeX converted to native OMML while currency strings remain literal text
    prose_text = "".join(t.text or "" for t in prose_p.findall(f".//{wq('t')}"))
    assert "$100" in prose_text
    assert "$4.5M" in prose_text
    assert "$1,200" in prose_text
    assert "US$50" in prose_text
    assert "$E =" not in prose_text
    assert "mc^2$" not in prose_text

    inline_omath = prose_p.find(mq("oMath"))
    assert inline_omath is not None
    assert "E" in "".join(inline_omath.itertext())
    inline_math_rf = inline_omath.find(f".//{mq('r')}/{wq('rPr')}/{wq('rFonts')}")
    assert inline_math_rf is not None and inline_math_rf.get(wq("ascii")) == "Cambria Math"

    disp_p = body_ps[3]
    disp_omp = disp_p.find(mq("oMathPara"))
    assert disp_omp is not None
    assert disp_p.find(f"{wq('pPr')}/{wq('spacing')}").get(wq("line")) == "240"

    # 4. Booktabs table remediation
    tbl = body.find(wq("tbl"))
    assert tbl is not None
    assert tbl.find(f".//{wq('shd')}") is None
    tbl_w = int(tbl.find(f"{wq('tblPr')}/{wq('tblW')}").get(wq("w")))
    grid_sum = sum(int(gc.get(wq("w"))) for gc in tbl.findall(f"{wq('tblGrid')}/{wq('gridCol')}"))
    assert tbl_w == contract.page.content_width_dxa
    assert grid_sum == contract.page.content_width_dxa

    rows = tbl.findall(wq("tr"))
    assert rows[0].find(f"{wq('trPr')}/{wq('tblHeader')}") is not None
    for row in rows:
        assert row.find(f"{wq('trPr')}/{wq('cantSplit')}") is not None
    for bdrs in tbl.findall(f".//{wq('tcBorders')}"):
        assert bdrs.find(wq("left")).get(wq("val")) == "nil"
        assert bdrs.find(wq("right")).get(wq("val")) == "nil"
    # Top=12, mid=6 on row 0; bottom=12 on last row
    row0_bdr = rows[0].find(f"{wq('tc')}/{wq('tcPr')}/{wq('tcBorders')}")
    assert row0_bdr.find(wq("top")).get(wq("sz")) == "12"
    assert row0_bdr.find(wq("bottom")).get(wq("sz")) == "6"
    last_bdr = rows[-1].find(f"{wq('tc')}/{wq('tcPr')}/{wq('tcBorders')}")
    assert last_bdr.find(wq("bottom")).get(wq("sz")) == "12"
    # Numeric columns (cols 1 and 2) right-aligned
    for col_idx in (1, 2):
        cell_jc = rows[1].findall(wq("tc"))[col_idx].find(f"{wq('p')}/{wq('pPr')}/{wq('jc')}")
        assert cell_jc is not None and cell_jc.get(wq("val")) == "right"

    # Header swept to monochrome, settings updateFields enabled
    hdr_col = header_root.find(f".//{wq('color')}")
    assert hdr_col is not None and hdr_col.get(wq("val")) == "000000"
    assert settings_root.find(wq("updateFields")).get(wq("val")) == "true"

    # 5. Idempotency: second run makes zero structural changes and yields identical canonical XML
    stats2 = remediate_docx(RemediateOptions(input_docx=out1, output_docx=out2, preset="monograph"))
    assert stats2["headings_promoted"] == 0
    assert stats2["latex_converted"] == 0
    assert stats2["direct_rpr_cleaned"] == 0
    assert stats2["tables_converted"] == 0
    assert stats2["omath_normalized"] == 0

    with zipfile.ZipFile(out1, "r") as z1, zipfile.ZipFile(out2, "r") as z2:
        c1 = etree.tostring(parse_xml_bytes(z1.read("word/document.xml")), method="c14n2")
        c2 = etree.tostring(parse_xml_bytes(z2.read("word/document.xml")), method="c14n2")
        assert c1 == c2


def test_remediate_redline_mode_emits_valid_tracked_changes(tmp_path: Path) -> None:
    src = tmp_path / "ugly.docx"
    out = tmp_path / "redlined.docx"
    expected_comments, expected_png = _build_ugly_docx(src)

    stats = remediate_docx(
        RemediateOptions(
            input_docx=src,
            output_docx=out,
            preset="monograph",
            redline=True,
            author="memo-docx",
        )
    )
    assert stats["redline"] is True
    assert stats["headings_promoted"] == 2
    assert stats["latex_converted"] == 2
    assert stats["revisions_added"] > 0

    with zipfile.ZipFile(out, "r") as zf:
        assert zf.read("word/comments.xml") == expected_comments
        assert zf.read("word/media/sample.png") == expected_png
        doc_root = parse_xml_bytes(zf.read("word/document.xml"))

    # Existing Reviewer revision (id=7) survives untouched
    reviewer_ins = doc_root.find(f".//{wq('ins')}[@{wq('id')}='7']")
    assert reviewer_ins is not None
    assert reviewer_ins.get(wq("author")) == "Reviewer"
    assert "".join(reviewer_ins.itertext()) == "verified text"

    # Emitted pPrChange, rPrChange, del, and ins all have memo-docx author and non-colliding IDs > 7
    ppr_changes = doc_root.findall(f".//{wq('pPrChange')}")
    rpr_changes = doc_root.findall(f".//{wq('rPrChange')}")
    dels = doc_root.findall(f".//{wq('del')}")
    new_ins = [el for el in doc_root.findall(f".//{wq('ins')}") if el.get(wq("author")) == "memo-docx"]

    assert len(ppr_changes) >= 2
    assert len(rpr_changes) >= 2
    assert len(dels) == 2
    assert len(new_ins) == 2

    seen_ids: set[int] = {7}
    for rev in [*ppr_changes, *rpr_changes, *dels, *new_ins]:
        assert rev.get(wq("author")) == "memo-docx"
        assert rev.get(wq("date"), "").endswith("Z")
        rev_id = int(rev.get(wq("id")))
        assert rev_id > 7
        assert rev_id not in seen_ids
        seen_ids.add(rev_id)

    # Verify schema placement: pPrChange is always last child of pPr; rPrChange is always last child of rPr
    for pc in ppr_changes:
        parent = pc.getparent()
        assert parent is not None and parent.tag == wq("pPr")
        assert parent[-1] is pc
        assert pc.find(wq("pPr")) is not None

    for rc in rpr_changes:
        parent = rc.getparent()
        assert parent is not None and parent.tag == wq("rPr")
        assert parent[-1] is rc
        assert rc.find(wq("rPr")) is not None

    # Original yellow shading & blue color must be preserved inside rPrChange history snapshot
    history_colors = [c.get(wq("val")) for rc in rpr_changes for c in rc.findall(f".//{wq('color')}")]
    assert any(c in ("0055AA", "1F4E79") for c in history_colors)

    # Deleted LaTeX text lives in w:del/w:r/w:delText and replacement OMML lives in w:ins
    del_texts = ["".join(d.findall(f".//{wq('delText')}")[0].itertext()) for d in dels]
    assert "$E = mc^2$" in del_texts
    assert r"$$\sum_{i=1}^{n} x_i$$" in del_texts
    assert any(ins.find(mq("oMath")) is not None for ins in new_ins)
    assert any(ins.find(mq("oMathPara")) is not None for ins in new_ins)
    # Display equation paragraph inside w:ins still gets single line spacing
    disp_ins = next(ins for ins in new_ins if ins.find(mq("oMathPara")) is not None)
    disp_p = disp_ins.getparent()
    assert disp_p is not None and disp_p.find(f"{wq('pPr')}/{wq('spacing')}").get(wq("line")) == "240"


def test_remediate_preserves_code_blocks_and_equation_tables(tmp_path: Path) -> None:
    doc = Document()
    code_p = doc.add_paragraph()
    code_ppr = code_p._p.get_or_add_pPr()
    etree.SubElement(code_ppr, wq("pStyle")).set(wq("val"), "SourceCode")
    code_p.add_run("price = $x + y$")

    # 1-row 2-col equation layout table containing oMath must not be mangled into Booktabs
    eq_tbl = doc.add_table(rows=1, cols=2)
    eq_p = eq_tbl.cell(0, 0).paragraphs[0]
    om = etree.SubElement(eq_p._p, mq("oMath"))
    mr = etree.SubElement(om, mq("r"))
    mt = etree.SubElement(mr, mq("t"))
    mt.text = "a=b"
    eq_tbl.cell(0, 1).text = "(1)"

    src = tmp_path / "code_and_eq.docx"
    out = tmp_path / "code_and_eq_out.docx"
    doc.save(str(src))

    stats = remediate_docx(RemediateOptions(input_docx=src, output_docx=out, preset="monograph"))
    assert stats["latex_converted"] == 0
    assert stats["tables_converted"] == 0
    assert stats["omath_normalized"] == 1

    with zipfile.ZipFile(out, "r") as zf:
        doc_root = parse_xml_bytes(zf.read("word/document.xml"))

    body = doc_root.find(wq("body"))
    assert body is not None
    code_out = body.findall(wq("p"))[0]
    assert "".join(t.text or "" for t in code_out.findall(f".//{wq('t')}")) == "price = $x + y$"
    assert code_out.find(f".//{mq('oMath')}") is None
    # Equation table kept without tblHeader
    out_tbl = body.find(wq("tbl"))
    assert out_tbl.find(f".//{wq('tblHeader')}") is None


def test_remediate_chinese_headings_custom_style_preservation_and_inplace(tmp_path: Path) -> None:
    doc = Document()
    # Add a custom style that must survive ensure_style_definitions
    custom_style = etree.SubElement(doc.styles.element, wq("style"))
    custom_style.set(wq("type"), "paragraph")
    custom_style.set(wq("styleId"), "CustomCallout")
    etree.SubElement(custom_style, wq("name")).set(wq("val"), "Custom Callout")

    p1 = doc.add_paragraph()
    r1 = p1.add_run("第一章 研究背景")
    r1.bold = True
    r1.font.size = Pt(14)

    p2 = doc.add_paragraph()
    r2 = p2.add_run("1.1.1 关键细节")
    r2.bold = True
    r2.font.size = Pt(10.5)

    # Pre-existing Heading 1 with direct color/size override
    h_existing = doc.add_heading("", level=1)
    hr = h_existing.add_run("Existing Heading")
    hr.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
    hr.font.size = Pt(18)

    target = tmp_path / "inplace.docx"
    doc.save(str(target))

    # In-place remediation (input_docx == output_docx)
    stats = remediate_docx(RemediateOptions(input_docx=target, output_docx=target, preset="monograph"))
    assert stats["headings_promoted"] == 2
    assert stats["direct_rpr_cleaned"] >= 3

    with zipfile.ZipFile(target, "r") as zf:
        doc_root = parse_xml_bytes(zf.read("word/document.xml"))
        styles_root = parse_xml_bytes(zf.read("word/styles.xml"))

    assert styles_root.find(f"{wq('style')}[@{wq('styleId')}='CustomCallout']") is not None
    ps = doc_root.find(wq("body")).findall(wq("p"))
    assert ps[0].find(f"{wq('pPr')}/{wq('pStyle')}").get(wq("val")) == "Heading1"
    assert ps[1].find(f"{wq('pPr')}/{wq('pStyle')}").get(wq("val")) == "Heading3"
    assert ps[2].find(f"{wq('pPr')}/{wq('pStyle')}").get(wq("val")) == "Heading1"
    assert ps[2].find(f".//{wq('color')}") is None
    assert ps[2].find(f".//{wq('sz')}") is None
