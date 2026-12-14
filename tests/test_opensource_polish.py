from __future__ import annotations

import importlib.util
import json
import subprocess
import sys
import zipfile
from pathlib import Path

from docx import Document
from docx.shared import Pt, RGBColor

from memo_docx.cli import main as cli_main
from memo_docx.compile import compile_memo
from memo_docx.models import CompileOptions, RemediateOptions
from memo_docx.ooxml import mq, parse_xml_bytes, wq
from memo_docx.remediate import find_markdown_emphasis_spans, remediate_docx

REPO_ROOT = Path(__file__).resolve().parent.parent


def test_leading_title_promotion_and_section_heading_guard(tmp_path: Path) -> None:
    src = tmp_path / "postmortem.docx"
    out = tmp_path / "postmortem_clean.docx"
    doc = Document()

    p_title = doc.add_paragraph()
    rt = p_title.add_run("Distributed KV-Cache Tail-Latency Postmortem")
    rt.bold = True
    rt.font.size = Pt(18)
    rt.font.name = "Arial"
    rt.font.color.rgb = RGBColor(0x1D, 0x4E, 0xD8)

    p_h1 = doc.add_paragraph()
    rh1 = p_h1.add_run("1. Root Cause Analysis")
    rh1.bold = True
    rh1.font.size = Pt(14)

    doc.add_paragraph("Body explanation paragraph.")
    doc.save(str(src))

    stats = remediate_docx(RemediateOptions(input_docx=src, output_docx=out, preset="monograph"))
    assert stats["qa"]["passed"] is True
    assert stats["headings_promoted"] == 2
    assert stats["qa"]["stats"]["headings"] == 1

    with zipfile.ZipFile(out, "r") as zf:
        doc_root = parse_xml_bytes(zf.read("word/document.xml"))
        styles_root = parse_xml_bytes(zf.read("word/styles.xml"))

    paras = doc_root.find(wq("body")).findall(wq("p"))
    assert paras[0].find(f"{wq('pPr')}/{wq('pStyle')}").get(wq("val")) == "Title"
    assert paras[1].find(f"{wq('pPr')}/{wq('pStyle')}").get(wq("val")) == "Heading1"

    title_style = styles_root.find(f"{wq('style')}[@{wq('styleId')}='Title']")
    assert title_style is not None
    assert title_style.find(f"{wq('pPr')}/{wq('outlineLvl')}") is None
    assert title_style.find(f"{wq('pPr')}/{wq('pBdr')}") is None

    sec_src = tmp_path / "section_start.docx"
    sec_out = tmp_path / "section_start_clean.docx"
    doc2 = Document()
    p_intro = doc2.add_paragraph()
    ri = p_intro.add_run("Introduction")
    ri.bold = True
    ri.font.size = Pt(16)
    p_m = doc2.add_paragraph()
    rm = p_m.add_run("Methodology")
    rm.bold = True
    rm.font.size = Pt(14)
    doc2.save(str(sec_src))

    remediate_docx(RemediateOptions(input_docx=sec_src, output_docx=sec_out, preset="monograph"))
    with zipfile.ZipFile(sec_out, "r") as zf:
        doc2_root = parse_xml_bytes(zf.read("word/document.xml"))
    p0_style = doc2_root.find(f"{wq('body')}/{wq('p')}/{wq('pPr')}/{wq('pStyle')}").get(wq("val"))
    assert p0_style == "Heading1"


def test_stray_markdown_emphasis_remediation_and_redline_safety(tmp_path: Path) -> None:
    spans = find_markdown_emphasis_spans(
        "**Incident**: *preemption* hit ***critical*** levels while p-values 0.004** and 0.01**,0.05** held."
    )
    assert [(s.inner, s.bold, s.italic) for s in spans] == [
        ("Incident", True, False),
        ("preemption", False, True),
        ("critical", True, True),
    ]

    src = tmp_path / "md_draft.docx"
    clean = tmp_path / "md_clean.docx"
    redline = tmp_path / "md_redline.docx"

    doc = Document()
    h = doc.add_heading("1. Findings", level=1)
    assert h is not None
    p = doc.add_paragraph()
    r1 = p.add_run("Observed **KV ")
    r1.font.name = "Arial"
    r1.font.color.rgb = RGBColor(0x1D, 0x4E, 0xD8)
    r2 = p.add_run("fragmentation** and *tail spikes* at $P_{99} = 120$ ($128/hr ($USD), p=0.004**).")
    r2.font.name = "Arial"
    r2.font.color.rgb = RGBColor(0x1D, 0x4E, 0xD8)
    doc.save(str(src))

    s_clean = remediate_docx(RemediateOptions(input_docx=src, output_docx=clean, preset="monograph"))
    assert s_clean["qa"]["passed"] is True
    assert s_clean["markdown_converted"] == 2
    assert s_clean["latex_converted"] == 1

    with zipfile.ZipFile(clean, "r") as zf:
        clean_root = parse_xml_bytes(zf.read("word/document.xml"))
    body_p = clean_root.find(wq("body")).findall(wq("p"))[1]
    visible = "".join(t.text or "" for t in body_p.findall(f".//{wq('t')}"))
    assert "**" not in visible.replace("0.004**", "")
    assert "0.004**" in visible
    assert "$128/hr ($USD)" in visible
    assert body_p.find(f".//{wq('r')}/{wq('rPr')}/{wq('b')}") is not None
    assert body_p.find(f".//{wq('r')}/{wq('rPr')}/{wq('i')}") is not None
    assert body_p.find(f".//{mq('oMath')}") is not None

    s_red = remediate_docx(RemediateOptions(input_docx=src, output_docx=redline, preset="monograph", redline=True))
    assert s_red["qa"]["passed"] is True
    assert s_red["markdown_converted"] == 2
    with zipfile.ZipFile(redline, "r") as zf:
        red_root = parse_xml_bytes(zf.read("word/document.xml"))
    del_texts = ["".join(d.itertext()) for d in red_root.findall(f".//{wq('del')}")]
    assert "**KV fragmentation**" in del_texts
    assert "*tail spikes*" in del_texts


def test_csv_table_column_mappings_dollar_headers_and_ref_prefix_dedup(tmp_path: Path) -> None:
    proj = tmp_path / "finops"
    proj.mkdir()
    (proj / "spend.csv").write_text(
        "pool,od_k,blended_k,save\nGPU,210.0,126.0,0.40\n",
        encoding="utf-8",
    )
    md = proj / "memo.md"
    md.write_text(
        "# 1. Cost Review\n\n"
        "See Table @tbl:spend, Figure @fig:curve, and Equation @eq:cost.\n\n"
        "$$ c = x + y $$ {#eq:cost}\n\n"
        "![Cost curve.](curve.png){#fig:curve}\n\n"
        "```csv-table\n"
        "source: spend.csv\n"
        "id: tbl:spend\n"
        "caption: Spend summary.\n"
        "columns:\n"
        "  - col: pool\n"
        "    header: Pool\n"
        "  - col: od_k\n"
        "    header: On-Demand ($k)\n"
        "    format: num1\n"
        "  - col: blended_k\n"
        "    header: Blended ($k)\n"
        "    format: num1\n"
        "  - col: save\n"
        "    header: Savings\n"
        "    format: pct1\n"
        "```\n",
        encoding="utf-8",
    )
    from PIL import Image

    Image.new("RGB", (64, 32), (255, 255, 255)).save(proj / "curve.png", format="PNG")
    out = proj / "memo.docx"
    res = compile_memo(CompileOptions(input_md=md, output_docx=out))
    assert res["qa"]["passed"] is True

    with zipfile.ZipFile(out, "r") as zf:
        doc_root = parse_xml_bytes(zf.read("word/document.xml"))

    body = doc_root.find(wq("body"))
    prose = "".join(t.text or "" for t in body.findall(wq("p"))[1].findall(f".//{wq('t')}"))
    assert "Table Table" not in prose
    assert "Figure Figure" not in prose
    assert "Equation Eq." not in prose
    assert "See Table 1, Figure 1, and Eq. (1)." == prose

    data_tbl = [t for t in body.findall(wq("tbl")) if len(t.findall(wq("tr"))) == 2][0]
    header_cells = ["".join(tc.itertext()).strip() for tc in data_tbl.findall(wq("tr"))[0].findall(wq("tc"))]
    assert header_cells == ["Pool", "On-Demand ($k)", "Blended ($k)", "Savings"]


def test_cli_init_optional_output_install_skill_recovery_hints_and_sync(tmp_path: Path, capsys) -> None:
    root_skill = (REPO_ROOT / "SKILL.md").read_bytes()
    bundled_skill = (REPO_ROOT / "memo_docx" / "assets" / "skill" / "SKILL.md").read_bytes()
    assert root_skill == bundled_skill

    spaced_dir = tmp_path / "dir with space" / "starter"
    rc = cli_main(["init", str(spaced_dir), "--template", "research", "--json"])
    assert rc == 0
    init_payload = json.loads(capsys.readouterr().out)
    assert f'"{spaced_dir / "memo.md"}"' in init_payload["next_command"]

    rc_comp = cli_main(
        [
            "compile",
            str(spaced_dir / "memo.md"),
            "--bibliography",
            str(spaced_dir / "references.bib"),
            "--csl",
            "en-numeric",
            "--verify-hashes",
            str(spaced_dir / "hashes.json"),
            "--json",
        ]
    )
    assert rc_comp == 0
    capsys.readouterr()
    default_compiled = spaced_dir / "memo.docx"
    assert default_compiled.is_file()

    rc_rem = cli_main(["remediate", str(default_compiled), "--redline", "--json"])
    assert rc_rem == 0
    capsys.readouterr()
    assert (spaced_dir / "memo.redline.docx").is_file()

    skill_dest = tmp_path / "installed_skill"
    assert cli_main(["install-skill", "--dest", str(skill_dest), "--json"]) == 0
    capsys.readouterr()
    helper = skill_dest / "scripts" / "memo_docx_cli.py"
    assert helper.is_file()
    proc = subprocess.run([sys.executable, str(helper), "doctor", "--json"], capture_output=True, text=True, check=True)
    assert json.loads(proc.stdout)["ready_for_compile"] is True

    colored_docx = tmp_path / "colored.docx"
    cdoc = Document()
    cdoc.add_heading("1. Section", level=1)
    for idx in range(4):
        p = cdoc.add_paragraph(f"Body line {idx}")
        if idx == 0:
            p.runs[0].font.color.rgb = RGBColor(0x0F, 0x76, 0x6E)
    cdoc.save(str(colored_docx))
    rc_qa = cli_main(["qa", str(colored_docx), "--json"])
    assert rc_qa == 1
    qa_out = json.loads(capsys.readouterr().out)
    assert qa_out["passed"] is False
    assert any("--no-monochrome" in h for h in qa_out.get("hints", []))

    rc_qa_nomono = cli_main(["qa", str(colored_docx), "--no-monochrome", "--json"])
    assert rc_qa_nomono == 0
    assert json.loads(capsys.readouterr().out)["passed"] is True


def test_examples_builder_stays_green() -> None:
    spec = importlib.util.spec_from_file_location("build_examples", REPO_ROOT / "examples" / "build_examples.py")
    assert spec is not None and spec.loader is not None
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    summary = mod.build_all_examples()
    assert set(summary) == {
        "01_ai_draft_rescue",
        "02_quant_research_briefing",
        "03_corporate_brand_template",
        "04_zh_quant_execution_spec",
    }


def test_surgical_remediation_preserves_styles_margins_colors_and_omml_color(tmp_path: Path, capsys) -> None:
    from docx.shared import Cm

    draft = tmp_path / "board_draft.docx"
    redlined = tmp_path / "board_redlined.docx"
    doc = Document()
    sec = doc.sections[0]
    sec.left_margin = Cm(3.1)
    sec.right_margin = Cm(3.1)

    p = doc.add_paragraph()
    r = p.add_run("Corporate **takeaway**: rate $r_t = x_t / y_t$ at $240/seat ($USD) with p=0.008**.")
    r.font.name = "Georgia"
    r.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)
    doc.save(str(draft))

    with zipfile.ZipFile(draft, "r") as z0:
        orig_styles = z0.read("word/styles.xml")
        orig_sect = parse_xml_bytes(z0.read("word/document.xml")).find(f".//{wq('sectPr')}")
        orig_left = orig_sect.find(wq("pgMar")).get(wq("left"))

    rc = cli_main(["remediate", str(draft), "-o", str(redlined), "--surgical", "--redline", "--json"])
    assert rc == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["qa"]["passed"] is True
    assert payload["markdown_converted"] == 1
    assert payload["latex_converted"] == 1
    assert payload["headings_promoted"] == 0
    assert payload["tables_converted"] == 0

    with zipfile.ZipFile(redlined, "r") as z1:
        assert z1.read("word/styles.xml") == orig_styles
        out_root = parse_xml_bytes(z1.read("word/document.xml"))

    assert out_root.find(f".//{wq('sectPrChange')}") is None
    out_left = out_root.find(f".//{wq('sectPr')}/{wq('pgMar')}").get(wq("left"))
    assert out_left == orig_left

    omml_col = out_root.find(f".//{mq('oMath')}//{mq('r')}/{wq('rPr')}/{wq('color')}")
    assert omml_col is not None and omml_col.get(wq("val")) == "1E293B"

    rc_qa = cli_main(
        ["qa", str(redlined), "--original", str(draft), "--surgical", "--strict", "--json"]
    )
    assert rc_qa == 0
    assert json.loads(capsys.readouterr().out)["passed"] is True


def test_cjk_yaml_abstract_toc_order_unprefixed_captions_localized_eq_and_hash_cli(tmp_path: Path, capsys) -> None:
    from PIL import Image

    proj = tmp_path / "zh_proj"
    (proj / "data").mkdir(parents=True)
    csv_file = proj / "data" / "res.csv"
    csv_file.write_text("algo,slip\nVWAP,3.18\n", encoding="utf-8")
    Image.new("RGB", (64, 32), (255, 255, 255)).save(proj / "curve.png", format="PNG")

    hashes_json = proj / "hashes.json"
    assert cli_main(["hash", str(proj / "data"), "-o", str(hashes_json), "--json"]) == 0
    hash_out = json.loads(capsys.readouterr().out)
    assert "data/res.csv" in hash_out["hashes"]

    assert cli_main(["doctor", "--json"]) == 0
    doc_out = json.loads(capsys.readouterr().out)
    assert "zh-gbt7714" in doc_out["csl_aliases"]

    md = proj / "memo.md"
    md.write_text(
        "---\n"
        'title: "日内自适应拆单冲击成本说明书"\n'
        'author: "量化执行组"\n'
        'date: "2026-12-01"\n'
        "abstract: |\n"
        "  本文评估自适应拆单滑点表现（{{csv:data/res.csv:algo=VWAP:slip:num2}} bps）。\n"
        "---\n\n"
        "# 1. 冲击模型\n\n"
        "无空格引用如@tbl:res所示、如图@fig:curve及由式@eq:imp计算：\n\n"
        "$$ I_t = \\eta \\sigma_t $$ {#eq:imp}\n\n"
        "![冲击成本收敛轨迹](curve.png){#fig:curve}\n\n"
        "```csv-table\n"
        "source: data/res.csv\n"
        "id: tbl:res\n"
        "caption: 算法回测滑点对比\n"
        "columns: [algo, slip]\n"
        "headers: [算法, 滑点(bps)]\n"
        "```\n",
        encoding="utf-8",
    )

    out_docx = proj / "memo.docx"
    res = compile_memo(
        CompileOptions(
            input_md=md,
            output_docx=out_docx,
            include_toc=True,
            verify_hashes_manifest=hashes_json,
        )
    )
    assert res["qa"]["passed"] is True

    with zipfile.ZipFile(out_docx, "r") as zf:
        doc_root = parse_xml_bytes(zf.read("word/document.xml"))
        styles_root = parse_xml_bytes(zf.read("word/styles.xml"))

    author_jc = styles_root.find(f"{wq('style')}[@{wq('styleId')}='Author']/{wq('pPr')}/{wq('jc')}")
    assert author_jc is not None and author_jc.get(wq("val")) == "center"

    body = doc_root.find(wq("body"))
    top_paras = [p for p in body if p.tag == wq("p")]
    top_styles = [
        p.find(f"{wq('pPr')}/{wq('pStyle')}").get(wq("val"))
        for p in top_paras
        if p.find(f"{wq('pPr')}/{wq('pStyle')}") is not None
    ]
    assert "AbstractTitle" not in top_styles
    assert top_styles.index("Abstract") < top_styles.index("TOCHeading")

    all_txt = "\n".join("".join(t.text or "" for t in p.findall(f".//{wq('t')}")) for p in body.findall(f".//{wq('p')}"))
    assert "摘要：本文评估" in all_txt
    assert "无空格引用如表 1所示、如图 1及由式 (1)计算：" in all_txt
    assert "表 1：算法回测滑点对比" in all_txt
    assert "图 1：冲击成本收敛轨迹" in all_txt
    assert "式 (1)" in all_txt


def test_all_11_agent_skill_targets_auto_detect_zh_init_and_ui_svgs(tmp_path: Path, monkeypatch, capsys) -> None:
    import re

    from lxml import etree

    from memo_docx.scaffold import SKILL_TARGETS

    assert set(SKILL_TARGETS) == {
        "agents",
        "claude",
        "codex",
        "cursor",
        "gemini",
        "copilot",
        "windsurf",
        "cline",
        "roo",
        "opencode",
        "hermes",
    }

    ws = tmp_path / "workspace"
    ws.mkdir()
    monkeypatch.chdir(ws)

    for target_name, (proj_rel, _global_rel) in SKILL_TARGETS.items():
        rc = cli_main(["install-skill", "--target", target_name, "--json"])
        assert rc == 0
        payload = json.loads(capsys.readouterr().out)
        expected = ws / proj_rel / "SKILL.md"
        assert expected.is_file()
        assert str(expected.parent) in payload["installed_dirs"]

    auto_ws = tmp_path / "auto_workspace"
    for dot_dir in (".claude", ".cursor", ".windsurf", ".gemini"):
        (auto_ws / dot_dir).mkdir(parents=True)
    monkeypatch.chdir(auto_ws)
    assert cli_main(["install-skill", "--target", "auto", "--json"]) == 0
    auto_out = json.loads(capsys.readouterr().out)
    assert len(auto_out["installed_dirs"]) == 4
    for dot_dir in (".claude", ".cursor", ".windsurf", ".gemini"):
        assert (auto_ws / dot_dir / "skills" / "memo-docx" / "SKILL.md").is_file()

    zh_starter = tmp_path / "zh_starter"
    assert cli_main(["init", str(zh_starter), "--template", "zh-research", "--json"]) == 0
    zh_init = json.loads(capsys.readouterr().out)
    assert "--csl zh-gbt7714" in zh_init["next_command"]

    assert (
        cli_main(
            [
                "compile",
                str(zh_starter / "memo.md"),
                "--bibliography",
                str(zh_starter / "references.bib"),
                "--csl",
                "zh-gbt7714",
                "--toc",
                "--verify-hashes",
                str(zh_starter / "hashes.json"),
                "--json",
            ]
        )
        == 0
    )
    zh_comp = json.loads(capsys.readouterr().out)
    assert zh_comp["qa"]["passed"] is True

    with zipfile.ZipFile(zh_starter / "memo.docx", "r") as zf:
        zh_styles = parse_xml_bytes(zf.read("word/styles.xml"))
    sub_rpr = zh_styles.find(f"{wq('style')}[@{wq('styleId')}='Subtitle']/{wq('rPr')}")
    assert sub_rpr is not None
    assert sub_rpr.find(wq("i")) is None

    ui_dir = REPO_ROOT / "docs" / "ui"
    expected_svgs = {
        f"{kind}-{lang}-{mode}.svg"
        for kind in ("hero", "works-with")
        for lang in ("en", "zh")
        for mode in ("light", "dark")
    }
    svg_files = sorted(ui_dir.glob("*.svg"))
    assert {p.name for p in svg_files} == expected_svgs
    assert not list(ui_dir.glob("agent-dock-*.svg"))
    assert not list(ui_dir.glob("bento-*.svg"))

    for svg_path in svg_files:
        raw_svg = svg_path.read_text(encoding="utf-8")
        root = etree.fromstring(raw_svg.encode("utf-8"))
        assert root.tag.endswith("svg")
        xml_ids = [el.get("id") for el in root.xpath(".//*[@id]")]
        assert len(xml_ids) == len(set(xml_ids)), f"Duplicate XML id in {svg_path.name}: {xml_ids}"
        if "-zh-" in svg_path.name:
            assert "Microsoft YaHei" in raw_svg

    for readme_name in ("README.md", "README.zh-CN.md"):
        readme_text = (REPO_ROOT / readme_name).read_text(encoding="utf-8")
        refs = re.findall(
            r"(?:docs/ui/[A-Za-z0-9._/-]+\.svg|docs/images/[A-Za-z0-9._/-]+\.png|examples/[A-Za-z0-9._/-]*)",
            readme_text,
        )
        assert refs, f"No docs/ui, docs/images, or examples references found in {readme_name}"
        for rel in refs:
            target = REPO_ROOT / rel
            if rel.endswith("/"):
                assert target.is_dir(), f"Missing directory {rel} referenced in {readme_name}"
            else:
                assert target.is_file(), f"Missing file {rel} referenced in {readme_name}"

