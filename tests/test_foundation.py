"""Behavioral tests for core contracts, OOXML primitives, and reference-doc generation."""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest

from memo_docx.models import StyleContract
from memo_docx.ooxml import parse_xml_bytes, wq
from memo_docx.presets import build_reference_docx, load_contract


@pytest.mark.parametrize("preset_name,expected_body_pt", [("monograph", 10.5), ("brief", 8.8)])
def test_builtin_presets_load_and_validate(preset_name: str, expected_body_pt: float) -> None:
    contract = load_contract(preset_name)
    assert contract.name == preset_name
    assert contract.body_size_pt == expected_body_pt
    assert contract.page.content_width_cm == pytest.approx(16.2, abs=1e-3)
    assert contract.monochrome is True


def test_contract_rejects_illegal_geometry() -> None:
    contract = load_contract("monograph")
    bad = contract.to_dict()
    bad["page"]["left_margin_cm"] = 11.0
    bad["page"]["right_margin_cm"] = 11.0
    with pytest.raises(ValueError):
        StyleContract.from_dict(bad)


def test_reference_docx_has_real_style_hierarchy_and_update_fields(tmp_path: Path) -> None:
    contract = load_contract("monograph")
    ref_path = tmp_path / "monograph.docx"
    build_reference_docx(contract, ref_path, header_title="Unit Test Header")

    with zipfile.ZipFile(ref_path, "r") as zf:
        styles = parse_xml_bytes(zf.read("word/styles.xml"))
        settings = parse_xml_bytes(zf.read("word/settings.xml"))
        doc = parse_xml_bytes(zf.read("word/document.xml"))

    style_map = {st.get(wq("styleId")): st for st in styles.findall(wq("style"))}
    for hid, expected_lvl in (("Heading1", "0"), ("Heading2", "1"), ("Heading3", "2")):
        assert hid in style_map
        ol = style_map[hid].find(f"{wq('pPr')}/{wq('outlineLvl')}")
        assert ol is not None and ol.get(wq("val")) == expected_lvl

    assert "Abstract" in style_map
    assert "TableNote" in style_map
    assert "Bibliography" in style_map
    assert len(styles.findall(f".//{wq('shd')}")) == 0
    assert len(doc.findall(f".//{wq('shd')}")) == 0

    upd = settings.find(wq("updateFields"))
    assert upd is not None and upd.get(wq("val")) == "true"
