"""Live visual rendering, layout inspection, before/after diff, and CI config tests."""

from __future__ import annotations

import sys
from pathlib import Path

import pytest
import yaml
from docx import Document
from lxml import etree
from PIL import Image, ImageDraw

from memo_docx.presets import build_reference_docx, load_contract
from memo_docx.render import (
    find_pdftoppm,
    find_soffice,
    inspect_rendered_pages,
    make_before_after_diff,
    render_and_inspect,
)

REPO_ROOT = Path(__file__).resolve().parent.parent


def _make_sample_docx(path: Path, heading: str, body_lines: list[str], *, use_preset: bool) -> Path:
    if use_preset:
        contract = load_contract("monograph")
        build_reference_docx(contract, path, header_title="Render Test Header")
        doc = Document(str(path))
        doc.add_heading(heading, level=1)
    else:
        doc = Document()
        doc.add_paragraph(heading)
    for line in body_lines:
        doc.add_paragraph(line)
    doc.save(str(path))
    return path


def test_find_external_render_tools_locally() -> None:
    soffice = find_soffice()
    pdftoppm = find_pdftoppm()
    assert soffice is not None and soffice.is_file()
    if sys.platform == "win32":
        assert soffice.name.lower() == "soffice.com"
    assert pdftoppm is not None and pdftoppm.is_file()


def test_live_libreoffice_render_and_inspect(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    docx_path = _make_sample_docx(
        tmp_path / "sample.docx",
        "1. Live Render Verification",
        [
            "This document is rendered via isolated LibreOffice and Poppler pdftoppm.",
            "Margins and layout should stay strictly within the 16.2 cm content width.",
        ],
        use_preset=True,
    )

    out_dir = tmp_path / "render_out"
    report = render_and_inspect(docx_path, out_dir, contract, renderer="libreoffice", dpi=120)

    assert report.renderer == "libreoffice"
    assert Path(report.pdf_path).is_file()
    assert report.page_count >= 1
    assert len(report.page_pngs) == report.page_count
    assert report.blank_pages == []
    assert report.margin_warnings == []

    first_png = Path(report.page_pngs[0])
    assert first_png.name == "page-01.png"
    assert first_png.is_file()
    with Image.open(first_png) as img:
        w, h = img.size
        assert w > 500 and h > 700


def test_inspect_rendered_pages_detects_blank_and_margin_overflow(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    page_w, page_h = 1000, 1414

    blank_png = tmp_path / "page-01.png"
    Image.new("RGB", (page_w, page_h), (255, 255, 255)).save(blank_png)

    clean_with_header = tmp_path / "page-02.png"
    img_clean = Image.new("RGB", (page_w, page_h), (255, 255, 255))
    draw_clean = ImageDraw.Draw(img_clean)
    draw_clean.rectangle([200, 250, 800, 450], fill=(0, 0, 0))
    # Header mark inside top margin band must be ignored by left/right overflow detector.
    draw_clean.rectangle([10, 20, 990, 45], fill=(0, 0, 0))
    img_clean.save(clean_with_header)

    overflow_png = tmp_path / "page-03.png"
    img_over = Image.new("RGB", (page_w, page_h), (255, 255, 255))
    draw_over = ImageDraw.Draw(img_over)
    draw_over.rectangle([200, 250, 800, 450], fill=(0, 0, 0))
    # Intrude into outer left margin and outer right margin inside the vertical body band.
    draw_over.rectangle([5, 500, 25, 560], fill=(0, 0, 0))
    draw_over.rectangle([975, 500, 995, 560], fill=(0, 0, 0))
    img_over.save(overflow_png)

    warnings, blanks = inspect_rendered_pages([blank_png, clean_with_header, overflow_png], contract)
    assert blanks == [1]
    assert len(warnings) == 2
    assert any("Page 3: left margin overflow" in w for w in warnings)
    assert any("Page 3: right margin overflow" in w for w in warnings)


def test_live_before_after_visual_diff(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    before_docx = _make_sample_docx(
        tmp_path / "before.docx",
        "Raw Draft Memorandum",
        ["Unstyled baseline draft with minimal layout."],
        use_preset=False,
    )
    after_docx = _make_sample_docx(
        tmp_path / "after.docx",
        "1. Polished Technical Memorandum",
        [
            "Styled monochrome memorandum compiled under the monograph contract.",
            "Includes structured headings, header rule, and page number footer.",
        ],
        use_preset=True,
    )

    diff_dir = tmp_path / "diff_out"
    diff_report = make_before_after_diff(
        before_docx,
        after_docx,
        diff_dir,
        contract,
        renderer="libreoffice",
        dpi=120,
        max_pages=4,
    )

    assert diff_report.before_pages >= 1
    assert diff_report.after_pages >= 1
    assert len(diff_report.side_by_side_pngs) >= 1
    assert len(diff_report.per_page_diff_ratio) == len(diff_report.side_by_side_pngs)
    assert diff_report.per_page_diff_ratio[0] > 0.0

    compare_png = Path(diff_report.side_by_side_pngs[0])
    single_before = diff_dir / "before" / "page-01.png"
    assert compare_png.is_file()
    with Image.open(single_before) as single_img, Image.open(compare_png) as comp_img:
        assert comp_img.size[0] > 2 * single_img.size[0]
        assert comp_img.size[1] > single_img.size[1]


def test_docker_and_ci_configs_are_wellformed() -> None:
    fonts_conf = REPO_ROOT / "docker" / "fonts-local.conf"
    dockerfile = REPO_ROOT / "docker" / "Dockerfile"
    ci_yml = REPO_ROOT / ".github" / "workflows" / "visual-ci.yml"

    assert fonts_conf.is_file()
    assert dockerfile.is_file()
    assert ci_yml.is_file()

    root = etree.fromstring(fonts_conf.read_bytes())
    families = {el.text for el in root.findall(".//family") if el.text}
    assert {"Times New Roman", "Liberation Serif", "Cambria Math", "STIX Two Math", "SimSun", "宋体", "Noto Serif CJK SC"} <= families

    docker_text = dockerfile.read_text(encoding="utf-8")
    for token in ("libreoffice-writer", "poppler-utils", "fonts-liberation", "fonts-noto-cjk", "fonts-stix", "/etc/fonts/local.conf", "fc-cache"):
        assert token in docker_text

    parsed_ci = yaml.safe_load(ci_yml.read_text(encoding="utf-8"))
    assert isinstance(parsed_ci, dict)
    assert "jobs" in parsed_ci
    assert "lint-test-visual" in parsed_ci["jobs"]


def test_render_rejects_missing_input_and_invalid_renderer(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    with pytest.raises(FileNotFoundError):
        render_and_inspect(tmp_path / "missing.docx", tmp_path / "out", contract)

    existing = _make_sample_docx(tmp_path / "x.docx", "H", ["Body"], use_preset=False)
    with pytest.raises(ValueError):
        render_and_inspect(existing, tmp_path / "out2", contract, renderer="unsupported")
