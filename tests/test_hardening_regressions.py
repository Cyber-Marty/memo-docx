"""Behavioral regression suite for packaging, OOXML losslessness, data binding, Lua/postprocess, QA, and rendering."""

from __future__ import annotations

import hashlib
import io
import json
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from lxml import etree
from PIL import Image, ImageDraw

import memo_docx.cli as cli_mod
from memo_docx.cli import main as cli_main
from memo_docx.compile import compile_memo
from memo_docx.databind import verify_hash_manifest
from memo_docx.models import CompileOptions, RemediateOptions
from memo_docx.ooxml import (
    PKG_REL_NS,
    build_complex_field_runs,
    mq,
    pack_docx_atomic,
    parse_xml_bytes,
    serialize_xml,
    unpacked_docx,
    wq,
)
from memo_docx.presets import build_reference_docx, load_contract
from memo_docx.qa import QaValidationError, validate_docx
from memo_docx.remediate import find_latex_spans, remediate_docx
from memo_docx.render import inspect_rendered_pages
from memo_docx.template_extract import extract_template

REPO_ROOT = Path(__file__).resolve().parent.parent


def _tiny_png_bytes() -> bytes:
    buf = io.BytesIO()
    Image.new("RGB", (12, 12), (20, 40, 80)).save(buf, format="PNG")
    return buf.getvalue()


def test_wheel_bundles_all_assets_and_build_presets_supports_output_dir(tmp_path: Path, capsys) -> None:
    rc = cli_main(["build-presets", "-o", str(tmp_path / "custom_presets"), "--json"])
    assert rc == 0
    built = json.loads(capsys.readouterr().out)["built"]
    assert len(built) == 2
    assert all(Path(p).is_file() for p in built)

    wheel_dir = tmp_path / "wheel_out"
    wheel_dir.mkdir()
    proc = subprocess.run(
        [sys.executable, "-m", "pip", "wheel", "--no-deps", "--no-build-isolation", str(REPO_ROOT), "-w", str(wheel_dir)],
        capture_output=True,
        text=True,
        check=False,
    )
    if proc.returncode != 0:
        proc = subprocess.run(
            ["uv", "build", "--wheel", str(REPO_ROOT), "--out-dir", str(wheel_dir)],
            capture_output=True,
            text=True,
            check=True,
        )
    wheels = list(wheel_dir.glob("memo_docx-*.whl"))
    assert len(wheels) == 1
    with zipfile.ZipFile(wheels[0], "r") as zf:
        names = set(zf.namelist())
    expected_assets = {
        "memo_docx/assets/filters/academic.lua",
        "memo_docx/assets/presets/monograph.json",
        "memo_docx/assets/presets/monograph.docx",
        "memo_docx/assets/presets/brief.json",
        "memo_docx/assets/presets/brief.docx",
        "memo_docx/assets/csl/memo-numeric-en.csl",
        "memo_docx/assets/csl/memo-author-date-en.csl",
        "memo_docx/assets/csl/memo-gbt7714-numeric.csl",
    }
    assert expected_assets <= names


def test_doctor_handles_missing_pandoc_gracefully(monkeypatch, capsys) -> None:
    def _raise_not_found() -> str:
        raise FileNotFoundError("no pandoc")

    monkeypatch.setattr(cli_mod, "get_pandoc_binary", _raise_not_found)
    rc = cli_main(["doctor", "--json"])
    assert rc == 1
    payload = json.loads(capsys.readouterr().out)
    assert payload["pandoc"] is None
    assert payload["ready_for_compile"] is False


def test_inplace_remediate_rolls_back_on_qa_failure(tmp_path: Path) -> None:
    doc = Document()
    for i in range(5):
        p = doc.add_paragraph()
        r = p.add_run(f"Paragraph {i} with broken macro $\\unknownmacro{{{i}}}$")
        r.font.color.rgb = RGBColor(0xCC, 0x00, 0x00)
    target = tmp_path / "inplace.docx"
    doc.save(str(target))
    before_digest = hashlib.sha256(target.read_bytes()).hexdigest()

    with pytest.raises(QaValidationError):
        remediate_docx(RemediateOptions(input_docx=target, output_docx=target, preset="monograph"))

    after_digest = hashlib.sha256(target.read_bytes()).hexdigest()
    assert after_digest == before_digest


def test_remediate_opt_out_flags_preserve_opted_out_features_and_pass_qa(tmp_path: Path, capsys) -> None:
    src = tmp_path / "draft.docx"
    doc = Document()
    h = doc.add_paragraph()
    hr = h.add_run("1. Section Title")
    hr.bold = True
    hr.font.size = Pt(16)
    hr.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)

    p = doc.add_paragraph()
    pr = p.add_run("Colored prose with $y = x^2 + 1$.")
    pr.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)

    tbl = doc.add_table(rows=2, cols=2)
    tbl.style = "Table Grid"
    tbl.cell(0, 0).text = "A"
    tbl.cell(0, 1).text = "B"
    tbl.cell(1, 0).text = "1"
    tbl.cell(1, 1).text = "2"
    doc.save(str(src))

    for flag, out_name in (
        ("--no-monochrome", "no_mono.docx"),
        ("--no-tables", "no_tables.docx"),
        ("--no-latex", "no_latex.docx"),
        ("--no-headings", "no_headings.docx"),
    ):
        out_path = tmp_path / out_name
        rc = cli_main(["remediate", str(src), "-o", str(out_path), flag, "--json"])
        out_str = capsys.readouterr().out
        assert rc == 0, f"{flag} failed: {out_str}"

    with zipfile.ZipFile(tmp_path / "no_mono.docx", "r") as zf:
        no_mono_root = parse_xml_bytes(zf.read("word/document.xml"))
    colors = [el.get(wq("val")) for el in no_mono_root.findall(f".//{wq('color')}")]
    assert "1F4E79" in colors

    with zipfile.ZipFile(tmp_path / "no_headings.docx", "r") as zf:
        no_head_root = parse_xml_bytes(zf.read("word/document.xml"))
    first_p = no_head_root.find(f"{wq('body')}/{wq('p')}")
    assert first_p is not None
    sz_el = first_p.find(f".//{wq('sz')}")
    assert sz_el is not None and sz_el.get(wq("val")) == "32"


def test_remediate_latex_across_inline_markers_hyperlinks_drawings_footnotes_and_lists(tmp_path: Path) -> None:
    src = tmp_path / "complex_inline.docx"
    out = tmp_path / "complex_inline_out.docx"
    doc = Document()

    p_markers = doc.add_paragraph()
    r_a = p_markers.add_run("Equation ")
    r_a.font.name = "Arial"
    crs = etree.SubElement(p_markers._p, wq("commentRangeStart"))
    crs.set(wq("id"), "1")
    p_markers.add_run("$x + ")
    pe = etree.SubElement(p_markers._p, wq("proofErr"))
    pe.set(wq("type"), "spellStart")
    p_markers.add_run("y = 1$")
    cre = etree.SubElement(p_markers._p, wq("commentRangeEnd"))
    cre.set(wq("id"), "1")
    cref_r = etree.SubElement(p_markers._p, wq("r"))
    etree.SubElement(cref_r, wq("commentReference")).set(wq("id"), "1")

    p_link = doc.add_paragraph()
    hl = etree.SubElement(p_link._p, wq("hyperlink"))
    hl_r = etree.SubElement(hl, wq("r"))
    etree.SubElement(hl_r, wq("t")).text = "See $a^2 + b^2 = c^2$"

    p_partial_head = doc.add_paragraph()
    r_ph1 = p_partial_head.add_run("2. Statistical Methodology")
    r_ph1.bold = True
    r_ph1.font.size = Pt(14)
    r_ph2 = p_partial_head.add_run(":")
    r_ph2.bold = False
    r_ph2.font.size = Pt(14)

    p_empty_slot = doc.add_paragraph()
    om_empty = etree.SubElement(p_empty_slot._p, mq("oMath"))
    f_empty = etree.SubElement(om_empty, mq("f"))
    etree.SubElement(f_empty, mq("num"))
    den_empty = etree.SubElement(f_empty, mq("den"))
    den_r = etree.SubElement(den_empty, mq("r"))
    etree.SubElement(den_r, mq("t")).text = "2"

    png_path = tmp_path / "dot.png"
    png_path.write_bytes(_tiny_png_bytes())
    p_draw = doc.add_paragraph()
    r_draw = p_draw.add_run()
    r_draw.add_picture(str(png_path), width=Cm(0.5))
    etree.SubElement(r_draw._r, wq("t")).text = " $z^2$"

    for idx in range(4):
        lp = doc.add_paragraph(style="List Bullet")
        lr = lp.add_run(f"List item {idx} with colored font")
        lr.font.name = "Calibri"
        lr.font.color.rgb = RGBColor(0x2B, 0x57, 0x9A)

    sdt = etree.SubElement(doc._body._body, wq("sdt"))
    sdt_c = etree.SubElement(sdt, wq("sdtContent"))
    sdt_p = etree.SubElement(sdt_c, wq("p"))
    sdt_r = etree.SubElement(sdt_p, wq("r"))
    sdt_rpr = etree.SubElement(sdt_r, wq("rPr"))
    etree.SubElement(sdt_rpr, wq("b"))
    etree.SubElement(sdt_rpr, wq("sz")).set(wq("val"), "30")
    etree.SubElement(sdt_r, wq("t")).text = "1. Heading Inside Content Control"

    sect_pr = doc.sections[0]._sectPr
    pg_bdrs = etree.SubElement(sect_pr, wq("pgBorders"))
    top_b = etree.SubElement(pg_bdrs, wq("top"))
    top_b.set(wq("val"), "single")
    top_b.set(wq("sz"), "6")
    top_b.set(wq("color"), "1F4E79")

    raw = tmp_path / "_raw.docx"
    doc.save(str(raw))
    with unpacked_docx(raw) as staging:
        (staging / "word" / "comments.xml").write_bytes(
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            b'<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            b'<w:comment w:id="1" w:author="Rev"><w:p><w:r><w:t>Note</w:t></w:r></w:p></w:comment>'
            b"</w:comments>"
        )
        (staging / "word" / "footnotes.xml").write_bytes(
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            b'<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            b'<w:footnote w:id="1"><w:p><w:r><w:t>Footnote math $\\alpha = 0.05$</w:t></w:r></w:p></w:footnote>'
            b"</w:footnotes>"
        )
        rels_file = staging / "word" / "_rels" / "document.xml.rels"
        rels_root = parse_xml_bytes(rels_file.read_bytes())
        for idx_rel, (rtype, target) in enumerate(
            (
                ("comments", "comments.xml"),
                ("footnotes", "footnotes.xml"),
            ),
            start=90,
        ):
            rel = etree.SubElement(rels_root, f"{{{PKG_REL_NS}}}Relationship")
            rel.set("Id", f"rId{idx_rel}")
            rel.set("Type", f"http://schemas.openxmlformats.org/officeDocument/2006/relationships/{rtype}")
            rel.set("Target", target)
        rels_file.write_bytes(serialize_xml(rels_root))
        pack_docx_atomic(staging, src)

    res = remediate_docx(RemediateOptions(input_docx=src, output_docx=out, preset="monograph"))
    assert res["qa"]["passed"] is True
    assert res["latex_converted"] == 4

    with zipfile.ZipFile(out, "r") as zf:
        doc_root = parse_xml_bytes(zf.read("word/document.xml"))
        fn_root = parse_xml_bytes(zf.read("word/footnotes.xml"))

    assert doc_root.find(f".//{wq('commentRangeStart')}[@{wq('id')}='1']") is not None
    assert doc_root.find(f".//{wq('commentRangeEnd')}[@{wq('id')}='1']") is not None
    assert doc_root.find(f".//{wq('drawing')}") is not None
    assert fn_root.find(f".//{mq('oMath')}") is not None


def test_redline_no_duplicate_prchange_tracks_tables_and_passes_standalone_qa(tmp_path: Path) -> None:
    src = tmp_path / "collab.docx"
    out = tmp_path / "collab_redline.docx"
    doc = Document()

    for idx in range(25):
        p = doc.add_paragraph()
        ppr = p._p.get_or_add_pPr()
        ppc = etree.SubElement(ppr, wq("pPrChange"))
        ppc.set(wq("id"), str(idx + 1))
        ppc.set(wq("author"), "Collab")
        ppc.set(wq("date"), "2026-01-01T00:00:00Z")
        etree.SubElement(ppc, wq("pPr"))
        r = p.add_run(f"Item {idx}")
        r.font.color.rgb = RGBColor(0x2E, 0x74, 0xB5)
        rpr = r._r.get_or_add_rPr()
        rpc = etree.SubElement(rpr, wq("rPrChange"))
        rpc.set(wq("id"), str(100 + idx))
        rpc.set(wq("author"), "Collab")
        rpc.set(wq("date"), "2026-01-01T00:00:00Z")
        etree.SubElement(rpc, wq("rPr"))

    hm = doc.add_paragraph()
    hm_r = hm.add_run("1. Heading with $x^2$")
    hm_r.bold = True
    hm_r.font.size = Pt(15)
    hm_r.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)

    p_ins = doc.add_paragraph()
    ins = etree.SubElement(p_ins._p, wq("ins"))
    ins.set(wq("id"), "300")
    ins.set(wq("author"), "Collab")
    ins.set(wq("date"), "2026-01-01T00:00:00Z")
    ins_r = etree.SubElement(ins, wq("r"))
    ins_rpr = etree.SubElement(ins_r, wq("rPr"))
    etree.SubElement(ins_rpr, wq("color")).set(wq("val"), "CC0000")
    etree.SubElement(ins_r, wq("t")).text = "Collaborator red text"

    tbl = doc.add_table(rows=2, cols=2)
    tbl.style = "Table Grid"
    tbl.cell(0, 0).text = "K"
    tbl.cell(0, 1).text = "V"
    tbl.cell(1, 0).text = "a"
    tbl.cell(1, 1).text = "1.0"
    doc.save(str(src))

    res = remediate_docx(RemediateOptions(input_docx=src, output_docx=out, preset="monograph", redline=True))
    assert res["qa"]["passed"] is True

    standalone = validate_docx(out, load_contract("monograph"))
    assert standalone.passed is True, standalone.to_json()

    with zipfile.ZipFile(out, "r") as zf:
        doc_root = parse_xml_bytes(zf.read("word/document.xml"))

    for ppr in doc_root.findall(f".//{wq('pPr')}"):
        assert len(ppr.findall(wq("pPrChange"))) <= 1
        tags = [etree.QName(ch).localname for ch in ppr]
        if "spacing" in tags and "rPr" in tags:
            assert tags.index("spacing") < tags.index("rPr")
    for rpr in doc_root.findall(f".//{wq('rPr')}"):
        assert len(rpr.findall(wq("rPrChange"))) <= 1

    assert doc_root.find(f".//{wq('tblPrChange')}") is not None
    assert doc_root.find(f".//{wq('tcPrChange')}") is not None


def test_merged_tables_nested_tables_1x2_math_data_table_and_landscape_section(tmp_path: Path) -> None:
    src = tmp_path / "tables_sections.docx"
    out = tmp_path / "tables_sections_out.docx"
    doc = Document()

    tbl = doc.add_table(rows=3, cols=4)
    tbl.cell(0, 0).merge(tbl.cell(0, 1)).text = "Group A"
    tbl.cell(0, 2).merge(tbl.cell(0, 3)).text = "Group B"
    tbl.cell(1, 0).merge(tbl.cell(1, 1)).text = "Metric"
    tbl.cell(1, 2).text = "12.5"
    tbl.cell(1, 3).text = "98.4"
    tbl.cell(2, 0).text = "Row2"
    tbl.cell(2, 1).merge(tbl.cell(2, 2)).text = "Span"
    tbl.cell(2, 3).text = "41.0"

    vtbl = doc.add_table(rows=3, cols=2)
    vtbl.cell(0, 0).merge(vtbl.cell(1, 0)).text = "Merged Header"
    vtbl.cell(0, 1).text = "Sub 1"
    vtbl.cell(1, 1).text = "Sub 2"
    vtbl.cell(2, 0).text = "Data L"
    vtbl.cell(2, 1).text = "3.14"

    outer = doc.add_table(rows=2, cols=2)
    outer.cell(0, 0).text = "Outer L"
    outer.cell(0, 1).text = "Outer R"
    outer.cell(1, 1).text = "Plain"
    inner = outer.cell(1, 0).add_table(rows=2, cols=5)
    for c_i in range(5):
        inner.cell(0, c_i).text = f"C{c_i}"
        inner.cell(1, c_i).text = str(c_i)

    data_1x2 = doc.add_table(rows=1, cols=2)
    data_1x2.cell(0, 0).text = "$x + 1$"
    data_1x2.cell(0, 1).text = " Observed metric"

    sec2 = doc.add_section()
    sec2.page_width = Cm(29.7)
    sec2.page_height = Cm(21.0)
    pg_sz = sec2._sectPr.find(wq("pgSz"))
    assert pg_sz is not None
    pg_sz.set(wq("orient"), "landscape")
    ltbl = doc.add_table(rows=2, cols=3)
    ltbl.cell(0, 0).text = "Wide A"
    ltbl.cell(0, 1).text = "Wide B"
    ltbl.cell(0, 2).text = "Wide C"
    ltbl.cell(1, 0).text = "10"
    ltbl.cell(1, 1).text = "20"
    ltbl.cell(1, 2).text = "30"

    doc.save(str(src))
    res = remediate_docx(RemediateOptions(input_docx=src, output_docx=out, preset="monograph"))
    assert res["qa"]["passed"] is True

    with zipfile.ZipFile(out, "r") as zf:
        doc_root = parse_xml_bytes(zf.read("word/document.xml"))

    top_tables = doc_root.find(wq("body")).findall(wq("tbl"))
    assert len(top_tables[0].findall(f"{wq('tblGrid')}/{wq('gridCol')}")) == 4

    vcell0 = top_tables[1].findall(wq("tr"))[0].findall(wq("tc"))[0]
    vbot = vcell0.find(f"{wq('tcPr')}/{wq('tcBorders')}/{wq('bottom')}")
    assert vbot is not None and vbot.get(wq("val")) == "nil"

    parent_tc = top_tables[2].findall(wq("tr"))[1].findall(wq("tc"))[0]
    parent_w = int(parent_tc.find(f"{wq('tcPr')}/{wq('tcW')}").get(wq("w")))
    nested_tbl = parent_tc.find(wq("tbl"))
    nested_w = int(nested_tbl.find(f"{wq('tblPr')}/{wq('tblW')}").get(wq("w")))
    assert nested_w < parent_w
    assert all(int(gc.get(wq("w"))) > 0 for gc in nested_tbl.findall(f"{wq('tblGrid')}/{wq('gridCol')}"))

    assert top_tables[3].find(f"{wq('tblPr')}/{wq('tblBorders')}") is not None

    final_sect = doc_root.find(f"{wq('body')}/{wq('sectPr')}")
    final_pgsz = final_sect.find(wq("pgSz"))
    assert final_pgsz.get(wq("orient")) == "landscape"
    assert int(final_pgsz.get(wq("w"))) > int(final_pgsz.get(wq("h")))


def test_currency_rates_escaped_markdown_and_extract_template_hygiene(tmp_path: Path) -> None:
    for sample in (
        "Price is $100/yr ($USD).",
        "Burn is $50/user ($10M) and revenue is $100/user ($20B).",
        "Fee is $10/unit+$2/order ($1M).",
    ):
        assert find_latex_spans(sample) == []

    plain_path = tmp_path / "plain.docx"
    plain_doc = Document()
    plain_doc.add_paragraph("Plain monochrome document.")
    img_p = tmp_path / "logo.png"
    img_p.write_bytes(_tiny_png_bytes())
    plain_doc.add_paragraph().add_run().add_picture(str(img_p), width=Cm(1.0))
    raw_plain = tmp_path / "_raw_plain.docx"
    plain_doc.save(str(raw_plain))
    with unpacked_docx(raw_plain) as staging:
        (staging / "word" / "comments.xml").write_bytes(
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            b'<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            b'<w:comment w:id="0" w:author="Secret"><w:p><w:r><w:t>Confidential</w:t></w:r></w:p></w:comment>'
            b"</w:comments>"
        )
        pack_docx_atomic(staging, plain_path)

    c_json, ref_docx = extract_template(plain_path, tmp_path / "tpl", name="clean_tpl")
    contract = load_contract(contract_path=c_json)
    assert contract.monochrome is True
    with zipfile.ZipFile(ref_docx, "r") as zf:
        names = set(zf.namelist())
    assert "word/comments.xml" not in names
    assert not any(n.startswith("word/media/") for n in names)


def test_databind_security_fences_escaping_and_compile_crossrefs_headers_toc(tmp_path: Path) -> None:
    outside_csv = tmp_path / "outside.csv"
    outside_csv.write_text("k,v\nx,1.0\n", encoding="utf-8")

    proj = tmp_path / "proj"
    proj.mkdir()
    listed = proj / "listed.csv"
    listed.write_text("id,label,price\na,_em_text_,$100/$USD\n", encoding="utf-8")
    unlisted = proj / "unlisted.csv"
    unlisted.write_text("id,val\na,9.9\n", encoding="utf-8")

    digest = hashlib.sha256(listed.read_bytes()).hexdigest()

    short_manifest = proj / "short.json"
    short_manifest.write_text(json.dumps({"listed.csv": digest[:4]}), encoding="utf-8")
    with pytest.raises(ValueError):
        verify_hash_manifest(short_manifest, proj)

    traversal_manifest = proj / "trav.json"
    traversal_manifest.write_text(json.dumps({"../outside.csv": digest}), encoding="utf-8")
    with pytest.raises(ValueError):
        verify_hash_manifest(traversal_manifest, proj)

    valid_manifest = proj / "hashes.json"
    valid_manifest.write_text(json.dumps({"listed.csv": digest}), encoding="utf-8")

    md_unlisted = proj / "unlisted.md"
    md_unlisted.write_text("# H\n\nVal: {{csv:unlisted.csv:id=a:val:num1}}\n", encoding="utf-8")
    with pytest.raises(ValueError):
        compile_memo(
            CompileOptions(
                input_md=md_unlisted,
                output_docx=proj / "fail.docx",
                verify_hashes_manifest=valid_manifest,
            )
        )
    assert not (proj / "fail.docx").exists()

    md_dangling = proj / "dangling.md"
    md_dangling.write_text("# 1. Sec\n\nBroken @eq:missing.\n", encoding="utf-8")
    with pytest.raises(ValueError, match="Unresolved cross-reference"):
        compile_memo(CompileOptions(input_md=md_dangling, output_docx=proj / "dangling.docx"))

    md_dup = proj / "dup.md"
    md_dup.write_text("# 1. Sec\n\n$$a=1$$ {#eq:x}\n\n$$b=2$$ {#eq:x}\n", encoding="utf-8")
    with pytest.raises(ValueError, match="Duplicate"):
        compile_memo(CompileOptions(input_md=md_dup, output_docx=proj / "dup.docx"))

    img_file = proj / "plot.png"
    img_file.write_bytes(_tiny_png_bytes())

    ref_doc = proj / "custom_ref.docx"
    Document().save(str(ref_doc))

    good_md = proj / "good.md"
    good_md.write_text(
        "---\ntitle: \"Memo Title\"\n---\n\n"
        "Introductory paragraph after TOC.\n\n"
        "# 1. Methods\n\n"
        "Significance: p<0.01\\*\\*,q<0.05\\*\\* and Total was \\$100 + tax (\\$x) at $100/yr ($USD).\n\n"
        "Inline code untouched: `{{csv:unlisted.csv:0:val}}`.\n\n"
        "~~~~markdown\n"
        "```csv-table\n"
        "source: nonexistent.csv\n"
        "```\n"
        "~~~~\n\n"
        "- Tight list equation:\n"
        "  $$ y_i = \\beta x_i $$ {#eq:tight}\n\n"
        "::: {#eq:divbox}\n"
        "$$ z = x + y $$\n\n"
        "Explanation inside div preserved.\n"
        ":::\n\n"
        "![](plot.png){#fig:nocap}\n\n"
        "```csv-table\n"
        "source: listed.csv\n"
        "caption: \"Table 1: Literal Escaping\"\n"
        "label: lit\n"
        "columns: [id, label, price]\n"
        "headers: [ID, Label, Price]\n"
        "```\n\n"
        "See @eq:tight, @eq:divbox, @fig:nocap, and @tbl:lit.[^1]\n\n"
        "[^1]: Footnote referencing @eq:tight and @tbl:lit.\n",
        encoding="utf-8",
    )

    out_docx = proj / "good.docx"
    res = compile_memo(
        CompileOptions(
            input_md=good_md,
            output_docx=out_docx,
            reference_docx=ref_doc,
            header_title="Synthesized Running Header",
            include_toc=True,
            verify_hashes_manifest=valid_manifest,
        )
    )
    assert res["qa"]["passed"] is True

    with zipfile.ZipFile(out_docx, "r") as zf:
        doc_root = parse_xml_bytes(zf.read("word/document.xml"))
        fn_root = parse_xml_bytes(zf.read("word/footnotes.xml"))
        hdr_files = [n for n in zf.namelist() if n.startswith("word/header") and n.endswith(".xml")]
        assert len(hdr_files) >= 1
        hdr_texts = ["".join(parse_xml_bytes(zf.read(h)).itertext()) for h in hdr_files]

    assert any("Synthesized Running Header" in ht for ht in hdr_texts)
    fn_text = "".join(fn_root.itertext())
    assert "[[MEMO_REF" not in fn_text
    assert fn_root.find(f".//{wq('instrText')}") is not None

    body_ps = doc_root.find(wq("body")).findall(wq("p"))
    p_styles = [
        (p.find(f"{wq('pPr')}/{wq('pStyle')}").get(wq("val")) if p.find(f"{wq('pPr')}/{wq('pStyle')}") is not None else "Normal", "".join(p.itertext()))
        for p in body_ps
    ]
    toc_idx = next(i for i, (st, _) in enumerate(p_styles) if st == "TOCHeading")
    intro_idx = next(i for i, (_, txt) in enumerate(p_styles) if "Introductory paragraph after TOC." in txt)
    assert toc_idx < intro_idx

    all_text = "".join(doc_root.itertext())
    assert "Explanation inside div preserved." in all_text
    assert "_em_text_" in all_text
    assert "$100/$USD" in all_text
    assert "$100/yr ($USD)" in all_text


def test_qa_catches_false_negative_blind_spots_and_render_catches_header_only_blank_page(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    base = tmp_path / "base.docx"
    build_reference_docx(contract, base, header_title="QA Test")

    with unpacked_docx(base) as staging:
        doc_file = staging / "word" / "document.xml"
        doc_root = parse_xml_bytes(doc_file.read_bytes())
        body = doc_root.find(wq("body"))
        sect = body.find(wq("sectPr"))

        p = etree.Element(wq("p"))
        r = etree.SubElement(p, wq("r"))
        rpr = etree.SubElement(r, wq("rPr"))
        etree.SubElement(rpr, wq("highlight")).set(wq("val"), "yellow")
        etree.SubElement(r, wq("t")).text = "Highlighted text with [[MEMO_REF:eq:1]]"
        for fr in build_complex_field_runs("REF missing_bm \\h", cached_text="Eq. 1"):
            p.append(fr)
        sect.addprevious(p)

        om_p = etree.Element(wq("p"))
        om = etree.SubElement(om_p, mq("oMath"))
        frac = etree.SubElement(om, mq("f"))
        num = etree.SubElement(frac, mq("num"))
        mr = etree.SubElement(num, mq("r"))
        etree.SubElement(mr, mq("t")).text = ""
        den = etree.SubElement(frac, mq("den"))
        mr2 = etree.SubElement(den, mq("r"))
        etree.SubElement(mr2, mq("t")).text = "2"
        sect.addprevious(om_p)

        doc_file.write_bytes(serialize_xml(doc_root))
        bad_docx = tmp_path / "bad_blindspots.docx"
        pack_docx_atomic(staging, bad_docx)

    rep = validate_docx(bad_docx, contract)
    assert rep.passed is False
    found_ids = {f.rule_id for f in rep.findings}
    assert "MONOCHROME_ZERO_SHD" in found_ids
    assert "TEXT_ZERO_STRAY_MARKDOWN" in found_ids
    assert "FIELDS_NO_ERROR_STRINGS" in found_ids
    assert "OMML_ZERO_EMPTY_NODES" in found_ids

    header_only_png = tmp_path / "page-01.png"
    img = Image.new("RGB", (1241, 1754), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    draw.rectangle([140, 60, 1100, 75], fill=(0, 0, 0))
    draw.rectangle([580, 1680, 660, 1695], fill=(0, 0, 0))
    img.save(header_only_png)

    inner_bleed_png = tmp_path / "page-02.png"
    img2 = Image.new("RGB", (1241, 1754), (255, 255, 255))
    draw2 = ImageDraw.Draw(img2)
    draw2.rectangle([200, 300, 1000, 600], fill=(0, 0, 0))
    draw2.rectangle([1115, 400, 1140, 440], fill=(0, 0, 0))
    img2.save(inner_bleed_png)

    rgba_png = tmp_path / "page-03.png"
    img3 = Image.new("RGBA", (1241, 1754), (0, 0, 0, 0))
    draw3 = ImageDraw.Draw(img3)
    draw3.rectangle([200, 300, 1000, 600], fill=(0, 0, 0, 255))
    img3.save(rgba_png)

    warnings, blanks = inspect_rendered_pages([header_only_png, inner_bleed_png, rgba_png], contract)
    assert blanks == [1]
    assert len(warnings) == 1
    assert "Page 2: right margin overflow" in warnings[0]

    orig_anchored = tmp_path / "orig_anchored.docx"
    stripped_anchored = tmp_path / "stripped_anchored.docx"
    with unpacked_docx(base) as staging:
        (staging / "word" / "comments.xml").write_bytes(
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            b'<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            b'<w:comment w:id="9" w:author="R"><w:p><w:r><w:t>Anchor</w:t></w:r></w:p></w:comment>'
            b"</w:comments>"
        )
        rels_file = staging / "word" / "_rels" / "document.xml.rels"
        rels_root = parse_xml_bytes(rels_file.read_bytes())
        rel = etree.SubElement(rels_root, f"{{{PKG_REL_NS}}}Relationship")
        rel.set("Id", "rId99")
        rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments")
        rel.set("Target", "comments.xml")
        rels_file.write_bytes(serialize_xml(rels_root))

        doc_file = staging / "word" / "document.xml"
        doc_root = parse_xml_bytes(doc_file.read_bytes())
        body = doc_root.find(wq("body"))
        sect = body.find(wq("sectPr"))
        p = etree.Element(wq("p"))
        etree.SubElement(p, wq("commentRangeStart")).set(wq("id"), "9")
        r = etree.SubElement(p, wq("r"))
        etree.SubElement(r, wq("t")).text = "Anchored claim."
        etree.SubElement(p, wq("commentRangeEnd")).set(wq("id"), "9")
        sect.addprevious(p)
        doc_file.write_bytes(serialize_xml(doc_root))
        pack_docx_atomic(staging, orig_anchored)

        for tag in ("commentRangeStart", "commentRangeEnd"):
            for node in list(doc_root.findall(f".//{wq(tag)}")):
                node.getparent().remove(node)
        doc_file.write_bytes(serialize_xml(doc_root))
        pack_docx_atomic(staging, stripped_anchored)

    loss_rep = validate_docx(stripped_anchored, contract, original_docx=orig_anchored)
    assert loss_rep.passed is False
    assert any(f.rule_id == "LOSSLESS_PRESERVATION" for f in loss_rep.findings)
