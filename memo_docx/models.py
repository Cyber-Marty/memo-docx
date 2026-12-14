"""Typed domain contracts for memo-docx."""

from __future__ import annotations

import json
from dataclasses import asdict, dataclass, field
from enum import StrEnum
from pathlib import Path
from typing import Any

import yaml

DXA_PER_CM = 566.9291338583
DXA_PER_PT = 20.0
CM_PER_INCH = 2.54


def cm_to_dxa(cm: float) -> int:
    return int(round(cm * DXA_PER_CM))


def pt_to_half_pt(pt: float) -> int:
    return int(round(pt * 2.0))


def pt_to_dxa(pt: float) -> int:
    return int(round(pt * DXA_PER_PT))


class QaSeverity(StrEnum):
    ERROR = "error"
    WARNING = "warning"


@dataclass(frozen=True)
class PageGeometry:
    width_cm: float = 21.0
    height_cm: float = 29.7
    top_margin_cm: float = 2.2
    bottom_margin_cm: float = 2.2
    left_margin_cm: float = 2.4
    right_margin_cm: float = 2.4
    header_distance_cm: float = 1.2
    footer_distance_cm: float = 1.2
    different_first_page: bool = True

    @property
    def content_width_cm(self) -> float:
        return round(self.width_cm - self.left_margin_cm - self.right_margin_cm, 4)

    @property
    def content_width_dxa(self) -> int:
        return cm_to_dxa(self.content_width_cm)


@dataclass(frozen=True)
class FontStack:
    latin: str = "Times New Roman"
    east_asia: str = "宋体"
    math: str = "Cambria Math"
    mono: str = "Times New Roman"
    ci_latin_fallback: str = "Liberation Serif"
    ci_east_asia_fallback: str = "Noto Serif CJK SC"
    ci_math_fallback: str = "STIX Two Math"


@dataclass(frozen=True)
class HeadingSpec:
    size_pt: float
    bold: bool = True
    italic: bool = False
    space_before_pt: float = 10.0
    space_after_pt: float = 4.0
    line_spacing: float = 1.2
    bottom_border_eighth_pt: int | None = None
    color_hex: str | None = None


@dataclass(frozen=True)
class BooktabsSpec:
    top_rule_eighth_pt: int = 12
    mid_rule_eighth_pt: int = 6
    bottom_rule_eighth_pt: int = 12
    header_font_pt: float = 8.5
    body_font_pt: float = 8.5
    cell_pad_tb_dxa: int = 45
    cell_pad_lr_dxa: int = 55
    forbid_vertical_rules: bool = True
    forbid_shading: bool = True
    repeat_header_row: bool = True
    cant_split_rows: bool = True


@dataclass(frozen=True)
class StyleContract:
    name: str
    description: str
    monochrome: bool = True
    text_color_hex: str = "000000"
    body_size_pt: float = 10.5
    body_line_spacing: float = 1.25
    body_space_after_pt: float = 4.0
    title_size_pt: float = 16.0
    subtitle_size_pt: float = 10.5
    abstract_size_pt: float = 9.5
    caption_size_pt: float = 9.5
    note_size_pt: float = 8.5
    header_size_pt: float = 8.5
    footer_size_pt: float = 9.0
    equation_num_width_cm: float = 2.1
    max_direct_rpr_ratio: float = 0.25
    page: PageGeometry = field(default_factory=PageGeometry)
    fonts: FontStack = field(default_factory=FontStack)
    booktabs: BooktabsSpec = field(default_factory=BooktabsSpec)
    h1: HeadingSpec = field(
        default_factory=lambda: HeadingSpec(
            size_pt=13.5, space_before_pt=12.0, space_after_pt=5.0, bottom_border_eighth_pt=6
        )
    )
    h2: HeadingSpec = field(
        default_factory=lambda: HeadingSpec(size_pt=11.5, space_before_pt=9.0, space_after_pt=3.5)
    )
    h3: HeadingSpec = field(
        default_factory=lambda: HeadingSpec(size_pt=10.5, space_before_pt=6.0, space_after_pt=2.5)
    )

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    def to_json(self, indent: int = 2) -> str:
        return json.dumps(self.to_dict(), ensure_ascii=False, indent=indent)

    @classmethod
    def from_dict(cls, raw: dict[str, Any]) -> StyleContract:
        if not isinstance(raw, dict):
            raise ValueError("StyleContract payload must be a mapping.")
        data = dict(raw)
        if "page" in data and isinstance(data["page"], dict):
            data["page"] = PageGeometry(**data["page"])
        if "fonts" in data and isinstance(data["fonts"], dict):
            data["fonts"] = FontStack(**data["fonts"])
        if "booktabs" in data and isinstance(data["booktabs"], dict):
            data["booktabs"] = BooktabsSpec(**data["booktabs"])
        for hkey in ("h1", "h2", "h3"):
            if hkey in data and isinstance(data[hkey], dict):
                data[hkey] = HeadingSpec(**data[hkey])
        contract = cls(**data)
        contract.validate()
        return contract

    @classmethod
    def from_file(cls, path: Path) -> StyleContract:
        text = path.read_text(encoding="utf-8")
        if path.suffix.lower() in (".yaml", ".yml"):
            raw = yaml.safe_load(text)
        else:
            raw = json.loads(text)
        return cls.from_dict(raw)

    def validate(self) -> None:
        if self.page.content_width_cm <= 2.0:
            raise ValueError(f"Invalid page geometry: content width {self.page.content_width_cm} cm")
        if len(self.text_color_hex) != 6:
            raise ValueError(f"text_color_hex must be 6 hex digits, got {self.text_color_hex!r}")
        int(self.text_color_hex, 16)
        for hspec in (self.h1, self.h2, self.h3):
            if hspec.color_hex is not None:
                if len(hspec.color_hex) != 6:
                    raise ValueError(f"Heading color_hex must be 6 hex digits, got {hspec.color_hex!r}")
                int(hspec.color_hex, 16)
        if self.body_size_pt <= 0:
            raise ValueError("body_size_pt must be positive")
        if self.equation_num_width_cm <= 0 or self.equation_num_width_cm >= self.page.content_width_cm:
            raise ValueError("equation_num_width_cm must fit inside page content width")


@dataclass(frozen=True)
class QaFinding:
    rule_id: str
    severity: QaSeverity
    message: str
    location: str = ""
    count: int = 1


@dataclass(frozen=True)
class QaReport:
    target: str
    contract_name: str
    passed: bool
    stats: dict[str, int | float]
    findings: list[QaFinding] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "target": self.target,
            "contract_name": self.contract_name,
            "passed": self.passed,
            "stats": self.stats,
            "findings": [
                {
                    "rule_id": f.rule_id,
                    "severity": f.severity.value,
                    "message": f.message,
                    "location": f.location,
                    "count": f.count,
                }
                for f in self.findings
            ],
        }

    def to_json(self, indent: int = 2) -> str:
        return json.dumps(self.to_dict(), ensure_ascii=False, indent=indent)


@dataclass(frozen=True)
class RenderReport:
    docx_path: str
    pdf_path: str
    renderer: str
    page_count: int
    page_pngs: list[str]
    margin_warnings: list[str] = field(default_factory=list)
    blank_pages: list[int] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(frozen=True)
class VisualDiffReport:
    before_docx: str
    after_docx: str
    before_pages: int
    after_pages: int
    side_by_side_pngs: list[str]
    per_page_diff_ratio: list[float]

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(frozen=True)
class CompileOptions:
    input_md: Path
    output_docx: Path
    preset: str = "monograph"
    contract_path: Path | None = None
    reference_docx: Path | None = None
    bibliography: Path | None = None
    csl: str | Path | None = None
    header_title: str | None = None
    include_toc: bool = False
    toc_depth: int = 3
    emit_resolved_md: Path | None = None
    verify_hashes_manifest: Path | None = None
    run_qa: bool = True


@dataclass(frozen=True)
class RemediateOptions:
    input_docx: Path
    output_docx: Path
    preset: str = "monograph"
    contract_path: Path | None = None
    redline: bool = False
    author: str = "memo-docx"
    convert_latex_math: bool = True
    normalize_tables: bool = True
    normalize_headings: bool = True
    enforce_monochrome: bool = True
    surgical: bool = False
    preserve_source_layout: bool = False
    run_qa: bool = True
