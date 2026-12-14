"""Built-in style presets and Pandoc reference-doc generation."""

from __future__ import annotations

import os
import tempfile
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm

from memo_docx.models import StyleContract
from memo_docx.ooxml import (
    apply_page_geometry,
    build_complex_field_runs,
    ensure_settings_update_fields,
    ensure_style_definitions,
    get_or_add,
    pack_docx_atomic,
    parse_xml_bytes,
    serialize_xml,
    set_p_border,
    set_p_spacing,
    set_run_props,
    sweep_monochrome_part,
    unpacked_docx,
    wq,
)

PACKAGE_DIR = Path(__file__).resolve().parent
REPO_ROOT = PACKAGE_DIR.parent
ASSETS_DIR = PACKAGE_DIR / "assets"
PRESETS_DIR = ASSETS_DIR / "presets"
CSL_DIR = ASSETS_DIR / "csl"
FILTERS_DIR = ASSETS_DIR / "filters"

BUILTIN_PRESET_NAMES = ("monograph", "brief")
_FALLBACK_PRESET_CACHE: dict[str, Path] = {}


def list_presets() -> tuple[str, ...]:
    return BUILTIN_PRESET_NAMES


def load_contract(preset: str = "monograph", contract_path: Path | None = None) -> StyleContract:
    """Resolve a StyleContract from an explicit file or a built-in preset name."""
    if contract_path is not None:
        return StyleContract.from_file(contract_path)
    candidate = PRESETS_DIR / f"{preset}.json"
    if not candidate.exists():
        raise ValueError(f"Unknown preset {preset!r}. Expected one of {BUILTIN_PRESET_NAMES} or a contract file.")
    return StyleContract.from_file(candidate)


def get_reference_docx_path(preset: str = "monograph") -> Path:
    path = PRESETS_DIR / f"{preset}.docx"
    if path.is_file():
        return path
    cached = _FALLBACK_PRESET_CACHE.get(preset)
    if cached is not None and cached.is_file():
        return cached
    contract = load_contract(preset)
    cache_dir = Path(tempfile.mkdtemp(prefix="memo_docx_preset_"))
    fallback = cache_dir / f"{preset}.docx"
    build_reference_docx(contract, fallback)
    _FALLBACK_PRESET_CACHE[preset] = fallback
    return fallback


def build_reference_docx(
    contract: StyleContract,
    output_path: Path,
    *,
    header_title: str = "Technical Research Memorandum",
) -> Path:
    """Generate a clean Pandoc-compatible --reference-doc .docx from a StyleContract."""
    doc = Document()
    sec = doc.sections[0]
    pg = contract.page
    sec.page_width = Cm(pg.width_cm)
    sec.page_height = Cm(pg.height_cm)
    sec.top_margin = Cm(pg.top_margin_cm)
    sec.bottom_margin = Cm(pg.bottom_margin_cm)
    sec.left_margin = Cm(pg.left_margin_cm)
    sec.right_margin = Cm(pg.right_margin_cm)
    sec.header_distance = Cm(pg.header_distance_cm)
    sec.footer_distance = Cm(pg.footer_distance_cm)
    sec.different_first_page_header_footer = pg.different_first_page

    hp = sec.header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hp_ppr = get_or_add(hp._p, wq("pPr"), insert_first=True)
    set_p_spacing(hp_ppr, before_pt=0.0, after_pt=2.0, line_multiple=1.0)
    set_p_border(hp_ppr, "bottom", 4, contract.text_color_hex, space_pt=3)
    hr = hp.add_run(header_title)
    set_run_props(
        get_or_add(hr._r, wq("rPr"), insert_first=True),
        contract.fonts,
        size_pt=contract.header_size_pt,
        color_hex=contract.text_color_hex,
    )

    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp_ppr = get_or_add(fp._p, wq("pPr"), insert_first=True)
    set_p_spacing(fp_ppr, before_pt=2.0, after_pt=0.0, line_multiple=1.0)
    r_pre = fp.add_run("— ")
    set_run_props(
        get_or_add(r_pre._r, wq("rPr"), insert_first=True),
        contract.fonts,
        size_pt=contract.footer_size_pt,
        color_hex=contract.text_color_hex,
    )
    for fld_run in build_complex_field_runs(
        "PAGE",
        cached_text="1",
        fonts=contract.fonts,
        size_pt=contract.footer_size_pt,
        color_hex=contract.text_color_hex,
    ):
        fp._p.append(fld_run)
    r_post = fp.add_run(" —")
    set_run_props(
        get_or_add(r_post._r, wq("rPr"), insert_first=True),
        contract.fonts,
        size_pt=contract.footer_size_pt,
        color_hex=contract.text_color_hex,
    )

    fd, raw_tmp = tempfile.mkstemp(prefix="memo_ref_", suffix=".docx")
    os.close(fd)
    raw_path = Path(raw_tmp)
    try:
        doc.save(str(raw_path))
        with unpacked_docx(raw_path) as staging:
            styles_file = staging / "word" / "styles.xml"
            styles_root = parse_xml_bytes(styles_file.read_bytes())
            ensure_style_definitions(styles_root, contract)
            styles_file.write_bytes(serialize_xml(styles_root))

            doc_file = staging / "word" / "document.xml"
            doc_root = parse_xml_bytes(doc_file.read_bytes())
            sect_pr = doc_root.find(f".//{wq('sectPr')}")
            if sect_pr is not None:
                apply_page_geometry(sect_pr, contract)
            if contract.monochrome:
                sweep_monochrome_part(doc_root, contract.text_color_hex)
            doc_file.write_bytes(serialize_xml(doc_root))

            settings_file = staging / "word" / "settings.xml"
            if settings_file.exists():
                settings_root = parse_xml_bytes(settings_file.read_bytes())
                ensure_settings_update_fields(settings_root)
                settings_file.write_bytes(serialize_xml(settings_root))

            pack_docx_atomic(staging, output_path)
    finally:
        raw_path.unlink(missing_ok=True)
    return output_path


def rebuild_all_preset_reference_docs(output_dir: Path | None = None) -> list[Path]:
    target_dir = Path(output_dir) if output_dir is not None else PRESETS_DIR
    target_dir.mkdir(parents=True, exist_ok=True)
    outputs: list[Path] = []
    for name in BUILTIN_PRESET_NAMES:
        contract = load_contract(name)
        out = target_dir / f"{name}.docx"
        build_reference_docx(contract, out)
        outputs.append(out)
    return outputs
