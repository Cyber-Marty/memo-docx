from __future__ import annotations

import copy
import dataclasses
import os
import re
import subprocess
import tempfile
import zipfile
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Iterable, Literal, Sequence

from lxml import etree

from memo_docx.models import HeadingSpec, RemediateOptions, StyleContract, cm_to_dxa
from memo_docx.ooxml import (
    M_NS,
    R_NS,
    W_NS,
    apply_booktabs_to_table,
    apply_page_geometry,
    ensure_settings_update_fields,
    ensure_style_definitions,
    get_or_add,
    is_equation_layout_table,
    mq,
    normalize_display_math_spacing,
    normalize_omath_element,
    pack_docx_atomic,
    parse_xml_bytes,
    section_content_width_dxa_for_table,
    serialize_xml,
    sweep_monochrome_part,
    unpacked_docx,
    wq,
    xmlq,
)
from memo_docx.pandoc_runner import get_pandoc_binary
from memo_docx.presets import load_contract
from memo_docx.qa import QaValidationError, validate_docx
from memo_docx.template_extract import extract_contract

etree.register_namespace("w", W_NS)
etree.register_namespace("m", M_NS)
etree.register_namespace("r", R_NS)

_BODY_STYLE_IDS = frozenset({None, "Normal", "BodyText", "FirstParagraph", "Compact"})
_HEADING_STYLE_IDS = frozenset({"Heading1", "Heading2", "Heading3"})
_CODE_STYLE_IDS = frozenset({"SourceCode", "Code", "CodeBlock", "Preformatted", "VerbatimChar", "CodeChar"})
_BORDER_PRESERVE_STYLES = frozenset({"Title", "Abstract", "Heading1", "SourceCode", "Quote", "IntenseQuote", "BlockText"})
_FONT_SIZE_RPR_STRIP_TAGS = frozenset({wq("rFonts"), wq("sz"), wq("szCs")})
_COLOR_SHD_RPR_STRIP_TAGS = frozenset({wq("color"), wq("shd"), wq("highlight")})
_DIRECT_RPR_STRIP_TAGS = _FONT_SIZE_RPR_STRIP_TAGS | _COLOR_SHD_RPR_STRIP_TAGS
_INLINE_MARKER_START_TAGS = frozenset({wq("commentRangeStart"), wq("bookmarkStart"), wq("permStart")})
_INLINE_MARKER_END_TAGS = frozenset({wq("commentRangeEnd"), wq("bookmarkEnd"), wq("permEnd")})
_INLINE_MARKER_TAGS = _INLINE_MARKER_START_TAGS | _INLINE_MARKER_END_TAGS | frozenset({wq("proofErr")})
_REVISION_ANCESTOR_TAGS = frozenset(
    {
        wq("del"),
        wq("ins"),
        wq("pPrChange"),
        wq("rPrChange"),
        wq("tblPrChange"),
        wq("tcPrChange"),
        wq("sectPrChange"),
    }
)
_PR_CHANGE_TAGS = frozenset(
    {wq("pPrChange"), wq("rPrChange"), wq("tblPrChange"), wq("tcPrChange"), wq("sectPrChange")}
)

_SENTENCE_END_PUNCT = frozenset({".", "。", "；", ";", "!", "！", "?", "？"})
_CAPTION_PREFIX_RE = re.compile(
    r"^(?:Table|Figure|Fig\.|Chart|Listing|表|图)\s*\d+", re.IGNORECASE
)
_H3_NUM_RE = re.compile(r"^\d+\.\d+\.\d+\.?\s+\S")
_H2_NUM_RE = re.compile(r"^(?:\d+\.\d+\.?\s+\S|第[一二三四五六七八九十百零\d]+节|[（(][一二三四五六七八九十]+[）)]\s*\S)")
_H1_NUM_RE = re.compile(r"^(?:\d+\.\s+\S|第[一二三四五六七八九十百零\d]+[章部分]|[一二三四五六七八九十]+、\s*\S)")
_SECTION_ONLY_HEADING_RE = re.compile(
    r"^(?:abstract|executive\s+summary|summary|introduction|background|overview|"
    r"methods?|methodology|results?|discussion|conclusions?|references|bibliography|appendix|"
    r"摘要|执行摘要|引言|前言|绪论|研究背景|背景|概述|目录|参考文献|附录)\s*[:：]?$",
    re.IGNORECASE,
)

_BOLD_ITALIC_MD_RE = re.compile(r"(?<![*\\])\*\*\*(?![\s*])([^*\n]+?)(?<!\s)(?<!\\)\*\*\*(?!\*)")
_BOLD_MD_RE = re.compile(
    r"(?<!\\)(?:(?<=[A-Za-z0-9])\*\*(?![\s*,.;:!?\])，。；：！？、])|(?<![A-Za-z0-9*\\])\*\*(?![\s*]))"
    r"([^*\n]+?)(?<!\s)(?<!\\)\*\*(?!\*)"
)
_ITALIC_MD_RE = re.compile(
    r"(?<![*\w\\])\*(?![*\s])([A-Za-z][^*\n]{1,60}?[A-Za-z0-9])\*(?![*\w])"
)

_LATEX_CMD_RE = re.compile(r"\\[A-Za-z]+")
_MATH_OP_RE = re.compile(r"[=<>≤≥≠≈±×÷∈∉⊂⊆∪∩→⇒↔∞]")
_BIN_EXPR_RE = re.compile(r"[A-Za-z0-9)\]}]\s*[+\-*/]\s*[A-Za-z0-9(\\[{]")
_GREEK_OR_MATH_UNICODE_RE = re.compile(r"[\u0370-\u03ff\u2200-\u22ff]")
_SINGLE_VAR_OR_FN_RE = re.compile(r"^[A-Za-z](?:'|\([A-Za-z0-9,\s|]+\))?$")
_CURRENCY_PROSE_RE = re.compile(r"^\d[\d,]*(?:\.\d+)?[kKmMbBtT]?\s*(?:/[A-Za-z]+|\s+[A-Za-z]{2,})")
_THREE_WORDS_RE = re.compile(r"\b[a-z]{3,}\s+[a-z]{3,}\s+[a-z]{3,}\b")
_CURRENCY_PREFIX_RE = re.compile(r"(?:US|HK|AU|CA|NZ|NT|SG|S)$", re.IGNORECASE)


@dataclass(frozen=True)
class _LatexSpan:
    start: int
    end: int
    latex: str
    display: bool


@dataclass(frozen=True)
class _MarkdownSpan:
    start: int
    end: int
    inner: str
    bold: bool
    italic: bool


@dataclass
class _RunSlice:
    start: int
    end: int
    run: etree._Element
    text: str


@dataclass(frozen=True)
class _InlineMarker:
    offset: int
    element: etree._Element
    kind: Literal["start", "end", "prooferr"]


class _RevisionTracker:
    def __init__(
        self,
        doc_root: etree._Element,
        *,
        enabled: bool,
        author: str,
        extra_roots: Sequence[etree._Element] = (),
    ) -> None:
        self.enabled = enabled
        self.author = author
        self.date_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        self.revisions_added = 0
        all_roots = [doc_root, *extra_roots]
        self._next_id = max((self._scan_max_id(r) for r in all_roots), default=0) + 1
        self._ppr_before: dict[etree._Element, etree._Element | None] = {}
        self._rpr_before: dict[etree._Element, etree._Element | None] = {}
        self._tblpr_before: dict[etree._Element, etree._Element | None] = {}
        self._tcpr_before: dict[etree._Element, etree._Element | None] = {}
        self._sectpr_before: dict[etree._Element, etree._Element] = {}
        self._preexisting_ppr_change: set[etree._Element] = {
            p
            for root in all_roots
            for p in root.findall(f".//{wq('p')}")
            if p.find(f"{wq('pPr')}/{wq('pPrChange')}") is not None
        }
        self._preexisting_rpr_change: set[etree._Element] = {
            r
            for root in all_roots
            for r in root.findall(f".//{wq('r')}")
            if r.find(f"{wq('rPr')}/{wq('rPrChange')}") is not None
        }
        self._preexisting_tblpr_change: set[etree._Element] = {
            tbl
            for root in all_roots
            for tbl in root.findall(f".//{wq('tbl')}")
            if tbl.find(f"{wq('tblPr')}/{wq('tblPrChange')}") is not None
        }
        self._preexisting_tcpr_change: set[etree._Element] = {
            tc
            for root in all_roots
            for tc in root.findall(f".//{wq('tc')}")
            if tc.find(f"{wq('tcPr')}/{wq('tcPrChange')}") is not None
        }
        self._preexisting_sectpr_change: set[etree._Element] = {
            sp
            for root in all_roots
            for sp in root.findall(f".//{wq('sectPr')}")
            if sp.find(wq("sectPrChange")) is not None
            or (sp.getparent() is not None and sp.getparent().tag == wq("sectPrChange"))
        }
        self.own_ins_nodes: set[etree._Element] = set()
        self.own_del_nodes: set[etree._Element] = set()

    @staticmethod
    def _scan_max_id(root: etree._Element) -> int:
        max_id = 0
        id_attr = wq("id")
        for el in root.iter():
            raw = el.get(id_attr)
            if raw is not None and raw.isdigit():
                val = int(raw)
                if val > max_id:
                    max_id = val
        return max_id

    def alloc_id(self) -> str:
        rev_id = self._next_id
        self._next_id += 1
        self.revisions_added += 1
        return str(rev_id)

    def make_revision_el(self, tag: str) -> etree._Element:
        el = etree.Element(wq(tag))
        el.set(wq("id"), self.alloc_id())
        el.set(wq("author"), self.author)
        el.set(wq("date"), self.date_iso)
        return el

    def snapshot_ppr(self, p: etree._Element) -> None:
        if not self.enabled:
            return
        if (
            p in self._ppr_before
            or p in self._preexisting_ppr_change
            or p.find(f"{wq('pPr')}/{wq('pPrChange')}") is not None
        ):
            return
        ppr = p.find(wq("pPr"))
        if ppr is None:
            self._ppr_before[p] = None
        else:
            snap = copy.deepcopy(ppr)
            for forbidden in (wq("pPrChange"), wq("sectPr")):
                for child in list(snap.findall(forbidden)):
                    snap.remove(child)
            self._ppr_before[p] = snap

    def snapshot_rpr(self, r: etree._Element) -> None:
        if not self.enabled:
            return
        if (
            r in self._rpr_before
            or r in self._preexisting_rpr_change
            or r.find(f"{wq('rPr')}/{wq('rPrChange')}") is not None
        ):
            return
        rpr = r.find(wq("rPr"))
        if rpr is None:
            self._rpr_before[r] = None
        else:
            snap = copy.deepcopy(rpr)
            for child in list(snap.findall(wq("rPrChange"))):
                snap.remove(child)
            self._rpr_before[r] = snap

    def snapshot_tblpr(self, tbl: etree._Element) -> None:
        if not self.enabled:
            return
        if (
            tbl in self._tblpr_before
            or tbl in self._preexisting_tblpr_change
            or tbl.find(f"{wq('tblPr')}/{wq('tblPrChange')}") is not None
        ):
            return
        tblpr = tbl.find(wq("tblPr"))
        if tblpr is None:
            self._tblpr_before[tbl] = None
        else:
            snap = copy.deepcopy(tblpr)
            for child in list(snap.findall(wq("tblPrChange"))):
                snap.remove(child)
            self._tblpr_before[tbl] = snap

    def snapshot_tcpr(self, tc: etree._Element) -> None:
        if not self.enabled:
            return
        if (
            tc in self._tcpr_before
            or tc in self._preexisting_tcpr_change
            or tc.find(f"{wq('tcPr')}/{wq('tcPrChange')}") is not None
        ):
            return
        tcpr = tc.find(wq("tcPr"))
        if tcpr is None:
            self._tcpr_before[tc] = None
        else:
            snap = copy.deepcopy(tcpr)
            for child in list(snap.findall(wq("tcPrChange"))):
                snap.remove(child)
            self._tcpr_before[tc] = snap

    def snapshot_sectpr(self, sect_pr: etree._Element) -> None:
        if not self.enabled:
            return
        parent = sect_pr.getparent()
        if parent is not None and parent.tag == wq("sectPrChange"):
            return
        if (
            sect_pr in self._sectpr_before
            or sect_pr in self._preexisting_sectpr_change
            or sect_pr.find(wq("sectPrChange")) is not None
        ):
            return
        snap = copy.deepcopy(sect_pr)
        for child in list(snap.findall(wq("sectPrChange"))):
            snap.remove(child)
        self._sectpr_before[sect_pr] = snap

    def _finalize_pr_map(
        self,
        snapshots: dict[etree._Element, etree._Element | None],
        pr_local: str,
        change_local: str,
        ignore_tags: tuple[str, ...],
    ) -> None:
        pr_q = wq(pr_local)
        change_q = wq(change_local)
        for owner, before_pr in snapshots.items():
            if owner.getparent() is None:
                continue
            current_pr = owner.find(pr_q)
            if current_pr is not None and current_pr.find(change_q) is not None:
                continue
            if _xml_props_equal(before_pr, current_pr, ignore_tags=ignore_tags):
                continue
            pr_el = get_or_add(owner, pr_q, insert_first=True)
            change = self.make_revision_el(change_local)
            change.append(copy.deepcopy(before_pr) if before_pr is not None else etree.Element(pr_q))
            pr_el.append(change)

    def finalize_property_changes(self) -> None:
        if not self.enabled:
            return

        self._finalize_pr_map(self._ppr_before, "pPr", "pPrChange", (wq("pPrChange"), wq("sectPr")))
        self._finalize_pr_map(self._rpr_before, "rPr", "rPrChange", (wq("rPrChange"),))
        self._finalize_pr_map(self._tblpr_before, "tblPr", "tblPrChange", (wq("tblPrChange"),))
        self._finalize_pr_map(self._tcpr_before, "tcPr", "tcPrChange", (wq("tcPrChange"),))

        for sect_pr, before_sectpr in self._sectpr_before.items():
            if sect_pr.getparent() is None:
                continue
            if sect_pr.find(wq("sectPrChange")) is not None:
                continue
            if _xml_props_equal(before_sectpr, sect_pr, ignore_tags=(wq("sectPrChange"),)):
                continue
            change = self.make_revision_el("sectPrChange")
            change.append(copy.deepcopy(before_sectpr))
            sect_pr.append(change)


def _xml_props_equal(
    a: etree._Element | None,
    b: etree._Element | None,
    *,
    ignore_tags: tuple[str, ...] = (),
) -> bool:
    def _norm(el: etree._Element | None) -> bytes:
        if el is None:
            return b""
        cloned = copy.deepcopy(el)
        for tag in ignore_tags:
            for child in list(cloned.findall(tag)):
                cloned.remove(child)
        if len(cloned) == 0 and not cloned.attrib:
            return b""
        return etree.tostring(cloned, method="c14n2")

    return _norm(a) == _norm(b)


def _get_p_style(p: etree._Element) -> str | None:
    ppr = p.find(wq("pPr"))
    if ppr is None:
        return None
    ps = ppr.find(wq("pStyle"))
    return ps.get(wq("val")) if ps is not None else None


def _get_r_style(r: etree._Element) -> str | None:
    rpr = r.find(wq("rPr"))
    if rpr is None:
        return None
    rs = rpr.find(wq("rStyle"))
    return rs.get(wq("val")) if rs is not None else None


def _is_bool_prop_on(parent: etree._Element | None, tag: str) -> bool:
    if parent is None:
        return False
    el = parent.find(wq(tag))
    if el is None:
        return False
    val = (el.get(wq("val")) or "").lower()
    return val not in ("0", "false", "none")


def _get_r_size_pt(r: etree._Element, p: etree._Element, default_pt: float) -> float:
    for rpr in (r.find(wq("rPr")), p.find(f"{wq('pPr')}/{wq('rPr')}")):
        if rpr is not None:
            sz = rpr.find(wq("sz"))
            if sz is not None:
                raw = sz.get(wq("val"))
                if raw and raw.isdigit():
                    return int(raw) / 2.0
    return default_pt


def _visible_paragraph_text(p: etree._Element) -> str:
    parts: list[str] = []
    del_tag = frozenset({wq("del")})
    for child in p:
        if child.tag == wq("del"):
            continue
        if child.tag == wq("r"):
            for t in child.findall(wq("t")):
                if t.text:
                    parts.append(t.text)
        elif child.tag == mq("oMath"):
            for mt in child.findall(f".//{mq('t')}"):
                if mt.text:
                    parts.append(mt.text)
        elif child.tag in (wq("ins"), wq("hyperlink")):
            for sub in child.iter():
                if sub.tag in (wq("t"), mq("t")) and not _has_ancestor_in(sub, del_tag):
                    if sub.text:
                        parts.append(sub.text)
    return "".join(parts)


def _is_inside_table(el: etree._Element) -> bool:
    cur = el.getparent()
    while cur is not None:
        if cur.tag == wq("tbl"):
            return True
        cur = cur.getparent()
    return False


def _iter_editable_non_table_paragraphs(container: etree._Element) -> list[etree._Element]:
    return [
        p
        for p in container.findall(f".//{wq('p')}")
        if not _is_inside_table(p) and not _has_ancestor_in(p, _REVISION_ANCESTOR_TAGS)
    ]


def _infer_heading_level(text: str, max_size_pt: float, contract: StyleContract) -> str:
    if _H3_NUM_RE.match(text):
        return "Heading3"
    if _H2_NUM_RE.match(text):
        return "Heading2"
    if _H1_NUM_RE.match(text):
        return "Heading1"

    h1_thresh = (contract.h1.size_pt + contract.h2.size_pt) / 2.0
    h2_thresh = (contract.h2.size_pt + contract.h3.size_pt) / 2.0
    if max_size_pt >= h1_thresh:
        return "Heading1"
    if max_size_pt >= h2_thresh:
        return "Heading2"
    return "Heading3"


def _detect_pseudo_heading(p: etree._Element, contract: StyleContract) -> str | None:
    if _get_p_style(p) not in _BODY_STYLE_IDS:
        return None
    if p.find(f".//{mq('oMathPara')}") is not None:
        return None
    if p.find(f".//{wq('drawing')}") is not None or p.find(f".//{wq('pict')}") is not None:
        return None
    if p.find(f".//{wq('br')}") is not None:
        return None

    text = _visible_paragraph_text(p).strip()
    if not text or len(text) > 120 or "\n" in text:
        return None
    if text[-1] in _SENTENCE_END_PUNCT:
        return None
    if _CAPTION_PREFIX_RE.match(text):
        return None

    text_runs = [
        r
        for r in _iter_editable_runs(p)
        if "".join(t.text or "" for t in r.findall(wq("t"))).strip()
    ]
    if not text_runs:
        return None

    ppr_rpr = p.find(f"{wq('pPr')}/{wq('rPr')}")
    p_bold = _is_bool_prop_on(ppr_rpr, "b")
    total_chars = 0
    bold_chars = 0
    for r in text_runs:
        r_txt = "".join(t.text or "" for t in r.findall(wq("t"))).strip()
        n_chars = len(r_txt)
        total_chars += n_chars
        rpr = r.find(wq("rPr"))
        b_el = rpr.find(wq("b")) if rpr is not None else None
        eff_bold = _is_bool_prop_on(rpr, "b") if b_el is not None else p_bold
        if eff_bold:
            bold_chars += n_chars

    if total_chars == 0 or (bold_chars / total_chars) < 0.9:
        return None

    sizes = [_get_r_size_pt(r, p, contract.body_size_pt) for r in text_runs]
    max_size = max(sizes)
    is_numbered = bool(_H3_NUM_RE.match(text) or _H2_NUM_RE.match(text) or _H1_NUM_RE.match(text))

    if max_size > contract.body_size_pt or is_numbered:
        return _infer_heading_level(text, max_size, contract)
    return None


def _heading_spec_for(style_id: str, contract: StyleContract) -> HeadingSpec:
    if style_id == "Heading1":
        return contract.h1
    if style_id == "Heading2":
        return contract.h2
    return contract.h3


def _collect_rpr_overrides(
    rpr: etree._Element,
    *,
    strip_redundant_bold: bool = False,
    strip_colors_and_shading: bool = True,
) -> list[etree._Element]:
    allowed_tags = _DIRECT_RPR_STRIP_TAGS if strip_colors_and_shading else _FONT_SIZE_RPR_STRIP_TAGS
    to_remove = [child for child in list(rpr) if child.tag in allowed_tags]
    if strip_redundant_bold:
        for btag in (wq("b"), wq("bCs")):
            el = rpr.find(btag)
            if el is not None and (el.get(wq("val")) or "").lower() not in ("0", "false", "none"):
                to_remove.append(el)
    return to_remove


def _strip_run_direct_overrides(
    r: etree._Element,
    revisions: _RevisionTracker,
    *,
    strip_redundant_bold: bool = False,
    strip_colors_and_shading: bool = True,
) -> bool:
    if _get_r_style(r) in _CODE_STYLE_IDS:
        return False
    rpr = r.find(wq("rPr"))
    if rpr is None:
        return False

    to_remove = _collect_rpr_overrides(
        rpr,
        strip_redundant_bold=strip_redundant_bold,
        strip_colors_and_shading=strip_colors_and_shading,
    )
    if not to_remove:
        return False

    revisions.snapshot_rpr(r)
    for child in to_remove:
        if child.getparent() is rpr:
            rpr.remove(child)
    if len(rpr) == 0 and not rpr.attrib and not revisions.enabled:
        r.remove(rpr)
    return True


def _strip_ppr_rpr_overrides(
    p: etree._Element,
    revisions: _RevisionTracker,
    *,
    strip_redundant_bold: bool = False,
    strip_colors_and_shading: bool = True,
) -> None:
    ppr = p.find(wq("pPr"))
    if ppr is None:
        return
    rpr = ppr.find(wq("rPr"))
    if rpr is None:
        return

    to_remove = _collect_rpr_overrides(
        rpr,
        strip_redundant_bold=strip_redundant_bold,
        strip_colors_and_shading=strip_colors_and_shading,
    )
    if not to_remove:
        return

    revisions.snapshot_ppr(p)
    for child in to_remove:
        if child.getparent() is rpr:
            rpr.remove(child)
    if len(rpr) == 0 and not rpr.attrib:
        ppr.remove(rpr)


def _iter_editable_runs(node: etree._Element) -> Iterable[etree._Element]:
    for child in node:
        if child.tag == wq("r"):
            yield child
        elif child.tag in (wq("hyperlink"), wq("smartTag"), wq("sdtContent")):
            yield from _iter_editable_runs(child)
        elif child.tag == wq("sdt"):
            sdt_c = child.find(wq("sdtContent"))
            if sdt_c is not None:
                yield from _iter_editable_runs(sdt_c)


def _first_visible_body_paragraph(body: etree._Element) -> etree._Element | None:
    for child in body:
        if child.tag == wq("tbl"):
            return None
        if child.tag != wq("p") or _has_ancestor_in(child, _REVISION_ANCESTOR_TAGS):
            continue
        if (
            _visible_paragraph_text(child).strip()
            or child.find(f".//{wq('drawing')}") is not None
            or child.find(f".//{wq('pict')}") is not None
            or child.find(f".//{mq('oMathPara')}") is not None
        ):
            return child
    return None


def _is_title_promotion_candidate(p: etree._Element, contract: StyleContract) -> bool:
    text = _visible_paragraph_text(p).strip()
    if not text or _SECTION_ONLY_HEADING_RE.match(text):
        return False
    if _H3_NUM_RE.match(text) or _H2_NUM_RE.match(text) or _H1_NUM_RE.match(text):
        return False
    text_runs = [
        r
        for r in _iter_editable_runs(p)
        if "".join(t.text or "" for t in r.findall(wq("t"))).strip()
    ]
    if not text_runs:
        return False
    max_size = max(_get_r_size_pt(r, p, contract.body_size_pt) for r in text_runs)
    return max_size >= contract.title_size_pt


def _normalize_headings(
    body: etree._Element,
    contract: StyleContract,
    revisions: _RevisionTracker,
    *,
    strip_colors_and_shading: bool = True,
) -> tuple[int, int]:
    promoted = 0
    rpr_cleaned = 0
    editable_paras = _iter_editable_non_table_paragraphs(body)
    has_existing_title = any(_get_p_style(p) == "Title" for p in editable_paras)
    detected_map = {p: _detect_pseudo_heading(p, contract) for p in editable_paras}
    total_heading_like = sum(
        1
        for p in editable_paras
        if _get_p_style(p) in _HEADING_STYLE_IDS or detected_map[p] is not None
    )
    first_visible_p = _first_visible_body_paragraph(body)
    promote_first_as_title = (
        not has_existing_title
        and total_heading_like >= 2
        and first_visible_p is not None
        and detected_map.get(first_visible_p) is not None
        and _is_title_promotion_candidate(first_visible_p, contract)
    )

    for p in editable_paras:
        target_heading = "Title" if (promote_first_as_title and p is first_visible_p) else detected_map[p]
        if target_heading is not None:
            revisions.snapshot_ppr(p)
            ppr = get_or_add(p, wq("pPr"), insert_first=True)
            ps = get_or_add(ppr, wq("pStyle"), insert_first=True)
            ps.set(wq("val"), target_heading)
            strip_tags = [wq("pBdr"), wq("spacing"), wq("outlineLvl")]
            if target_heading == "Title":
                strip_tags.append(wq("jc"))
            if strip_colors_and_shading:
                strip_tags.append(wq("shd"))
            for tag in strip_tags:
                for child in list(ppr.findall(tag)):
                    ppr.remove(child)
            promoted += 1

        style_id = _get_p_style(p)
        if style_id in _HEADING_STYLE_IDS or style_id == "Title":
            strip_bold = True if style_id == "Title" else _heading_spec_for(style_id, contract).bold
            ppr = p.find(wq("pPr"))
            if ppr is not None:
                check_tags = [wq("pBdr")]
                if strip_colors_and_shading:
                    check_tags.append(wq("shd"))
                extra = [
                    child
                    for tag in check_tags
                    for child in ppr.findall(tag)
                ]
                if extra:
                    revisions.snapshot_ppr(p)
                    for child in extra:
                        ppr.remove(child)
            _strip_ppr_rpr_overrides(
                p,
                revisions,
                strip_redundant_bold=strip_bold,
                strip_colors_and_shading=strip_colors_and_shading,
            )
            for run in _iter_editable_runs(p):
                if _strip_run_direct_overrides(
                    run,
                    revisions,
                    strip_redundant_bold=strip_bold,
                    strip_colors_and_shading=strip_colors_and_shading,
                ):
                    rpr_cleaned += 1

    return promoted, rpr_cleaned


def _clean_body_direct_formatting(
    container: etree._Element,
    contract: StyleContract,
    revisions: _RevisionTracker,
    *,
    skip_pseudo_headings: bool = False,
    strip_colors_and_shading: bool = True,
) -> int:
    rpr_cleaned = 0
    for p in _iter_editable_non_table_paragraphs(container):
        style_id = _get_p_style(p)
        if (
            style_id in _HEADING_STYLE_IDS
            or style_id in _CODE_STYLE_IDS
            or style_id in ("Title", "Subtitle")
            or (style_id is not None and style_id.upper().startswith("TOC"))
        ):
            continue
        if skip_pseudo_headings and _detect_pseudo_heading(p, contract) is not None:
            continue

        ppr = p.find(wq("pPr"))
        if ppr is not None:
            strip_ppr_tags: list[str] = []
            if strip_colors_and_shading:
                strip_ppr_tags.append(wq("shd"))
            if style_id in _BODY_STYLE_IDS and style_id not in _BORDER_PRESERVE_STYLES:
                strip_ppr_tags.append(wq("pBdr"))
            redundant_ppr = [
                child
                for tag in strip_ppr_tags
                for child in ppr.findall(tag)
            ]
            if redundant_ppr:
                revisions.snapshot_ppr(p)
                for child in redundant_ppr:
                    ppr.remove(child)

        _strip_ppr_rpr_overrides(
            p,
            revisions,
            strip_colors_and_shading=strip_colors_and_shading,
        )
        for run in _iter_editable_runs(p):
            if _strip_run_direct_overrides(
                run,
                revisions,
                strip_colors_and_shading=strip_colors_and_shading,
            ):
                rpr_cleaned += 1

        ppr_after = p.find(wq("pPr"))
        if ppr_after is not None and len(ppr_after) == 0 and not ppr_after.attrib and not revisions.enabled:
            p.remove(ppr_after)

    return rpr_cleaned


def _has_balanced_brackets(text: str) -> bool:
    depth = 0
    for ch in text:
        if ch in ("(", "["):
            depth += 1
        elif ch in (")", "]"):
            depth -= 1
            if depth < 0:
                return False
    return depth == 0


def _is_plausible_inline_latex(expr: str) -> bool:
    s = expr.strip()
    if not s or len(s) > 300 or "\n" in s:
        return False
    if _CURRENCY_PROSE_RE.match(s):
        return False

    has_cmd = bool(_LATEX_CMD_RE.search(s))
    if not has_cmd:
        if not _has_balanced_brackets(s):
            return False
        if _THREE_WORDS_RE.search(s):
            return False

    if has_cmd:
        return True
    if "_" in s or "^" in s:
        return True
    if _MATH_OP_RE.search(s):
        return True
    if _GREEK_OR_MATH_UNICODE_RE.search(s):
        return True
    if _BIN_EXPR_RE.search(s) and any(ch.isalpha() for ch in s):
        return True
    if _SINGLE_VAR_OR_FN_RE.match(s):
        return True
    return False


def _find_unescaped(text: str, needle: str, start: int) -> int:
    idx = start
    n = len(text)
    while idx < n:
        pos = text.find(needle, idx)
        if pos == -1:
            return -1
        bs = 0
        k = pos - 1
        while k >= 0 and text[k] == "\\":
            bs += 1
            k -= 1
        if bs % 2 == 0:
            return pos
        idx = pos + 1
    return -1


def find_latex_spans(text: str) -> list[_LatexSpan]:
    spans: list[_LatexSpan] = []
    n = len(text)
    i = 0

    while i < n:
        if text[i] == "\\" and i + 1 < n and text[i + 1] == "$":
            i += 2
            continue

        if text[i : i + 2] == "$$":
            end = _find_unescaped(text, "$$", i + 2)
            if end != -1:
                inner = text[i + 2 : end].strip()
                if inner:
                    spans.append(_LatexSpan(start=i, end=end + 2, latex=inner, display=True))
                    i = end + 2
                    continue
            i += 2
            continue

        if text[i] == "$":
            if i + 1 >= n or text[i + 1].isspace():
                i += 1
                continue
            prefix = text[max(0, i - 2) : i]
            if _CURRENCY_PREFIX_RE.search(prefix) and text[i + 1].isdigit():
                i += 1
                continue

            j = _find_unescaped(text, "$", i + 1)
            if j != -1 and j > i + 1:
                is_double = (j + 1 < n and text[j + 1] == "$") or text[j - 1] == "$"
                closing_ws = text[j - 1].isspace()
                followed_by_digit = j + 1 < n and text[j + 1].isdigit()
                if not is_double and not closing_ws and not followed_by_digit:
                    inner = text[i + 1 : j]
                    if _is_plausible_inline_latex(inner):
                        spans.append(_LatexSpan(start=i, end=j + 1, latex=inner.strip(), display=False))
                        i = j + 1
                        continue
            i += 1
            continue

        i += 1

    return spans


def _is_plain_text_run(el: etree._Element) -> bool:
    if el.tag != wq("r"):
        return False
    if _get_r_style(el) in _CODE_STYLE_IDS:
        return False
    has_t = False
    for child in el:
        if child.tag == wq("rPr"):
            continue
        if child.tag == wq("t"):
            has_t = True
            continue
        return False
    return has_t


def _convert_latex_batch(items: list[tuple[str, bool]]) -> dict[tuple[str, bool], etree._Element]:
    unique: list[tuple[str, bool]] = list(dict.fromkeys(items))
    if not unique:
        return {}

    blocks: list[str] = []
    for idx, (latex, is_display) in enumerate(unique):
        blocks.append(f"MEMODOCXMATH{idx}")
        cleaned = re.sub(r"\n\s*\n+", "\n", latex.strip())
        if is_display:
            blocks.append(f"$$\n{cleaned}\n$$")
        else:
            blocks.append(f"A ${cleaned}$ B")

    pandoc_bin = get_pandoc_binary()
    with tempfile.TemporaryDirectory(prefix="memo_docx_math_") as td:
        md_path = Path(td) / "math.md"
        docx_path = Path(td) / "math.docx"
        md_path.write_text("\n\n".join(blocks) + "\n", encoding="utf-8")
        subprocess.run(
            [pandoc_bin, str(md_path), "-f", "markdown+tex_math_dollars", "-t", "docx", "-o", str(docx_path)],
            check=True,
            capture_output=True,
            text=True,
        )
        with zipfile.ZipFile(docx_path, "r") as zf:
            doc_root = parse_xml_bytes(zf.read("word/document.xml"))

    body = doc_root.find(wq("body"))
    if body is None:
        return {}

    paragraphs = body.findall(wq("p"))
    results: dict[tuple[str, bool], etree._Element] = {}
    marker_re = re.compile(r"^MEMODOCXMATH(\d+)$")

    for p_idx, p in enumerate(paragraphs):
        txt = "".join(t.text or "" for t in p.findall(f".//{wq('t')}")).strip()
        m = marker_re.match(txt)
        if not m or p_idx + 1 >= len(paragraphs):
            continue
        item_idx = int(m.group(1))
        if item_idx >= len(unique):
            continue
        key = unique[item_idx]
        _, is_display = key
        math_p = paragraphs[p_idx + 1]
        if is_display:
            omp = math_p.find(f".//{mq('oMathPara')}")
            if omp is not None:
                results[key] = copy.deepcopy(omp)
            else:
                om = math_p.find(f".//{mq('oMath')}")
                if om is not None:
                    wrapped = etree.Element(mq("oMathPara"))
                    pr = etree.SubElement(wrapped, mq("oMathParaPr"))
                    jc = etree.SubElement(pr, mq("jc"))
                    jc.set(mq("val"), "center")
                    wrapped.append(copy.deepcopy(om))
                    results[key] = wrapped
        else:
            om = math_p.find(f".//{mq('oMath')}")
            if om is not None:
                results[key] = copy.deepcopy(om)

    return results


def _make_text_run(text: str, template_rpr: etree._Element | None, *, deleted: bool = False) -> etree._Element:
    run = etree.Element(wq("r"))
    if template_rpr is not None:
        run.append(copy.deepcopy(template_rpr))
    tag = wq("delText") if deleted else wq("t")
    t = etree.SubElement(run, tag)
    if text and (text[0].isspace() or text[-1].isspace()):
        t.set(xmlq("space"), "preserve")
    t.text = text
    return run


def _is_comment_ref_run(el: etree._Element) -> bool:
    if el.tag != wq("r"):
        return False
    non_rpr = [c for c in el if c.tag != wq("rPr")]
    return bool(non_rpr) and all(c.tag == wq("commentReference") for c in non_rpr)


def _marker_kind(el: etree._Element) -> str | None:
    if el.tag == wq("proofErr"):
        return "prooferr"
    if el.tag in _INLINE_MARKER_START_TAGS:
        return "start"
    if el.tag in _INLINE_MARKER_END_TAGS or _is_comment_ref_run(el):
        return "end"
    return None


def _split_mixed_runs(scope: etree._Element) -> None:
    for child in list(scope):
        if child.tag != wq("r") or _get_r_style(child) in _CODE_STYLE_IDS:
            continue
        content = [c for c in child if c.tag != wq("rPr")]
        has_t = any(c.tag == wq("t") for c in content)
        has_non_t = any(c.tag != wq("t") for c in content)
        if not (has_t and has_non_t):
            continue
        rpr = child.find(wq("rPr"))
        idx = list(scope).index(child)
        new_runs: list[etree._Element] = []
        cur_text_run: etree._Element | None = None
        for item in content:
            if item.tag == wq("t"):
                if cur_text_run is None:
                    cur_text_run = etree.Element(wq("r"))
                    if rpr is not None:
                        cur_text_run.append(copy.deepcopy(rpr))
                    new_runs.append(cur_text_run)
                cur_text_run.append(copy.deepcopy(item))
            else:
                cur_text_run = None
                other_run = etree.Element(wq("r"))
                if rpr is not None:
                    other_run.append(copy.deepcopy(rpr))
                other_run.append(copy.deepcopy(item))
                new_runs.append(other_run)
        scope.remove(child)
        for off, nr in enumerate(new_runs):
            scope.insert(idx + off, nr)


def _emit_plain_with_markers(
    run_slices: list[_RunSlice],
    markers: list[_InlineMarker],
    m_idx: int,
    start: int,
    end: int,
) -> tuple[list[etree._Element], int]:
    out: list[etree._Element] = []
    if start >= end:
        return out, m_idx
    for rs in run_slices:
        ov_s = max(start, rs.start)
        ov_e = min(end, rs.end)
        if ov_s < ov_e:
            while m_idx < len(markers) and markers[m_idx].offset <= ov_s:
                out.append(markers[m_idx].element)
                m_idx += 1
            chunk = rs.text[ov_s - rs.start : ov_e - rs.start]
            out.append(_make_text_run(chunk, rs.run.find(wq("rPr"))))
    return out, m_idx


def _convert_raw_latex_in_document(
    doc_root: etree._Element,
    revisions: _RevisionTracker,
) -> int:
    pending: list[
        tuple[etree._Element, etree._Element, list[etree._Element], list[_RunSlice], list[_InlineMarker], list[_LatexSpan]]
    ] = []
    batch_keys: list[tuple[str, bool]] = []

    for p in doc_root.findall(f".//{wq('p')}"):
        if _get_p_style(p) in _CODE_STYLE_IDS or _has_ancestor_in(p, _REVISION_ANCESTOR_TAGS):
            continue

        scopes = [p, *[child for child in p if child.tag == wq("hyperlink")]]
        for scope in scopes:
            if "$" in "".join(t.text or "" for r in scope.findall(wq("r")) for t in r.findall(wq("t"))):
                _split_mixed_runs(scope)

            seg_nodes: list[etree._Element] = []
            seg_has_text = False

            def _flush_segment(cur_p: etree._Element = p, cur_scope: etree._Element = scope) -> None:
                nonlocal seg_has_text
                if not seg_nodes or not seg_has_text:
                    seg_nodes.clear()
                    seg_has_text = False
                    return
                slices: list[_RunSlice] = []
                markers: list[_InlineMarker] = []
                offset = 0
                for node in seg_nodes:
                    mkind = _marker_kind(node)
                    if mkind is not None:
                        markers.append(_InlineMarker(offset=offset, element=node, kind=mkind))
                        continue
                    txt = "".join(t.text or "" for t in node.findall(wq("t")))
                    slices.append(_RunSlice(start=offset, end=offset + len(txt), run=node, text=txt))
                    offset += len(txt)
                full_text = "".join(s.text for s in slices)
                spans = find_latex_spans(full_text)
                if spans and slices:
                    pending.append((cur_p, cur_scope, list(seg_nodes), slices, markers, spans))
                    for sp in spans:
                        batch_keys.append((sp.latex, sp.display))
                seg_nodes.clear()
                seg_has_text = False

            for child in list(scope):
                if _is_plain_text_run(child):
                    seg_nodes.append(child)
                    seg_has_text = True
                elif _marker_kind(child) is not None:
                    seg_nodes.append(child)
                else:
                    _flush_segment()
            _flush_segment()

    if not pending:
        return 0

    omml_map = _convert_latex_batch(batch_keys)
    converted = 0

    for p, scope, seg_nodes, run_slices, markers, spans in pending:
        valid_spans = [sp for sp in spans if (sp.latex, sp.display) in omml_map]
        if not valid_spans:
            continue

        full_text = "".join(rs.text for rs in run_slices)
        replacement: list[etree._Element] = []
        cursor = 0
        m_idx = 0
        has_display = False

        for sp in valid_spans:
            plain_nodes, m_idx = _emit_plain_with_markers(run_slices, markers, m_idx, cursor, sp.start)
            replacement.extend(plain_nodes)
            while m_idx < len(markers) and markers[m_idx].offset <= sp.start:
                replacement.append(markers[m_idx].element)
                m_idx += 1

            pre_math: list[etree._Element] = []
            post_math: list[etree._Element] = []
            while m_idx < len(markers) and markers[m_idx].offset < sp.end:
                mk = markers[m_idx]
                if mk.kind == "start":
                    pre_math.append(mk.element)
                elif mk.kind == "end":
                    post_math.append(mk.element)
                elif mk.kind == "prooferr":
                    pass
                m_idx += 1

            omml = copy.deepcopy(omml_map[(sp.latex, sp.display)])
            if sp.display:
                has_display = True

            orig_rpr = None
            for rs in run_slices:
                if rs.end > sp.start:
                    orig_rpr = rs.run.find(wq("rPr"))
                    break
            if orig_rpr is not None:
                orig_col = orig_rpr.find(wq("color"))
                col_val = orig_col.get(wq("val")) if orig_col is not None else None
                if (
                    orig_col is not None
                    and col_val
                    and col_val.lower() != "auto"
                    and wq("themeColor") not in orig_col.attrib
                ):
                    for mr in omml.findall(f".//{mq('r')}"):
                        wrpr = mr.find(wq("rPr"))
                        if wrpr is None:
                            wrpr = etree.Element(wq("rPr"))
                            mrpr = mr.find(mq("rPr"))
                            if mrpr is not None:
                                mrpr.addnext(wrpr)
                            else:
                                mr.insert(0, wrpr)
                        c_el = get_or_add(wrpr, wq("color"))
                        c_el.set(wq("val"), col_val.upper())

            replacement.extend(pre_math)
            if revisions.enabled:
                del_el = revisions.make_revision_el("del")
                del_el.append(_make_text_run(full_text[sp.start : sp.end], orig_rpr, deleted=True))
                ins_el = revisions.make_revision_el("ins")
                ins_el.append(omml)
                revisions.own_del_nodes.add(del_el)
                revisions.own_ins_nodes.add(ins_el)
                replacement.append(del_el)
                replacement.append(ins_el)
            else:
                replacement.append(omml)
            replacement.extend(post_math)

            converted += 1
            cursor = sp.end

        tail_nodes, m_idx = _emit_plain_with_markers(run_slices, markers, m_idx, cursor, len(full_text))
        replacement.extend(tail_nodes)
        while m_idx < len(markers):
            replacement.append(markers[m_idx].element)
            m_idx += 1

        insert_pos = list(scope).index(seg_nodes[0])
        for node in seg_nodes:
            scope.remove(node)
        for offset_idx, node in enumerate(replacement):
            scope.insert(insert_pos + offset_idx, node)

        if has_display:
            revisions.snapshot_ppr(p)
            ppr = get_or_add(p, wq("pPr"), insert_first=True)
            sp_el = get_or_add(ppr, wq("spacing"))
            sp_el.set(wq("line"), "240")
            sp_el.set(wq("lineRule"), "auto")

    return converted


def find_markdown_emphasis_spans(text: str) -> list[_MarkdownSpan]:
    spans: list[_MarkdownSpan] = []

    def _overlaps(start: int, end: int) -> bool:
        return any(start < existing.end and end > existing.start for existing in spans)

    for pattern, is_bold, is_italic in (
        (_BOLD_ITALIC_MD_RE, True, True),
        (_BOLD_MD_RE, True, False),
        (_ITALIC_MD_RE, False, True),
    ):
        for match in pattern.finditer(text):
            s, e = match.span()
            inner = match.group(1)
            if inner and not _overlaps(s, e):
                spans.append(_MarkdownSpan(start=s, end=e, inner=inner, bold=is_bold, italic=is_italic))

    spans.sort(key=lambda sp: sp.start)
    return spans


def _build_emphasized_run(
    text: str,
    template_rpr: etree._Element | None,
    *,
    bold: bool,
    italic: bool,
    clean_direct_overrides: bool,
    strip_colors_and_shading: bool,
) -> etree._Element:
    new_rpr = copy.deepcopy(template_rpr) if template_rpr is not None else etree.Element(wq("rPr"))
    for ch in list(new_rpr.findall(wq("rPrChange"))):
        new_rpr.remove(ch)
    if clean_direct_overrides:
        for ch in _collect_rpr_overrides(new_rpr, strip_colors_and_shading=strip_colors_and_shading):
            if ch.getparent() is new_rpr:
                new_rpr.remove(ch)
    if bold:
        b_el = get_or_add(new_rpr, wq("b"))
        b_el.attrib.pop(wq("val"), None)
    if italic:
        i_el = get_or_add(new_rpr, wq("i"))
        i_el.attrib.pop(wq("val"), None)
    return _make_text_run(text, new_rpr if (len(new_rpr) > 0 or new_rpr.attrib) else None)


def _convert_stray_markdown_in_document(
    doc_root: etree._Element,
    revisions: _RevisionTracker,
    *,
    strip_colors_and_shading: bool = True,
) -> int:
    pending: list[
        tuple[etree._Element, list[etree._Element], list[_RunSlice], list[_InlineMarker], list[_MarkdownSpan]]
    ] = []

    for p in doc_root.findall(f".//{wq('p')}"):
        if _get_p_style(p) in _CODE_STYLE_IDS or _has_ancestor_in(p, _REVISION_ANCESTOR_TAGS):
            continue

        scopes = [p, *[child for child in p if child.tag == wq("hyperlink")]]
        for scope in scopes:
            if "*" in "".join(t.text or "" for r in scope.findall(wq("r")) for t in r.findall(wq("t"))):
                _split_mixed_runs(scope)

            seg_nodes: list[etree._Element] = []
            seg_has_text = False

            def _flush_segment(cur_scope: etree._Element = scope) -> None:
                nonlocal seg_has_text
                if not seg_nodes or not seg_has_text:
                    seg_nodes.clear()
                    seg_has_text = False
                    return
                slices: list[_RunSlice] = []
                markers: list[_InlineMarker] = []
                offset = 0
                for node in seg_nodes:
                    mkind = _marker_kind(node)
                    if mkind is not None:
                        markers.append(_InlineMarker(offset=offset, element=node, kind=mkind))
                        continue
                    txt = "".join(t.text or "" for t in node.findall(wq("t")))
                    slices.append(_RunSlice(start=offset, end=offset + len(txt), run=node, text=txt))
                    offset += len(txt)
                full_text = "".join(s.text for s in slices)
                spans = find_markdown_emphasis_spans(full_text)
                if spans and slices:
                    pending.append((cur_scope, list(seg_nodes), slices, markers, spans))
                seg_nodes.clear()
                seg_has_text = False

            for child in list(scope):
                if _is_plain_text_run(child):
                    seg_nodes.append(child)
                    seg_has_text = True
                elif _marker_kind(child) is not None:
                    seg_nodes.append(child)
                else:
                    _flush_segment()
            _flush_segment()

    converted = 0
    for scope, seg_nodes, run_slices, markers, spans in pending:
        full_text = "".join(rs.text for rs in run_slices)
        replacement: list[etree._Element] = []
        cursor = 0
        m_idx = 0

        for sp in spans:
            plain_nodes, m_idx = _emit_plain_with_markers(run_slices, markers, m_idx, cursor, sp.start)
            replacement.extend(plain_nodes)
            while m_idx < len(markers) and markers[m_idx].offset <= sp.start:
                replacement.append(markers[m_idx].element)
                m_idx += 1

            pre_nodes: list[etree._Element] = []
            post_nodes: list[etree._Element] = []
            while m_idx < len(markers) and markers[m_idx].offset < sp.end:
                mk = markers[m_idx]
                if mk.kind == "start":
                    pre_nodes.append(mk.element)
                elif mk.kind == "end":
                    post_nodes.append(mk.element)
                m_idx += 1

            orig_rpr = None
            for rs in run_slices:
                if rs.end > sp.start:
                    orig_rpr = rs.run.find(wq("rPr"))
                    break

            em_run = _build_emphasized_run(
                sp.inner,
                orig_rpr,
                bold=sp.bold,
                italic=sp.italic,
                clean_direct_overrides=revisions.enabled,
                strip_colors_and_shading=strip_colors_and_shading,
            )

            replacement.extend(pre_nodes)
            if revisions.enabled:
                del_el = revisions.make_revision_el("del")
                del_el.append(_make_text_run(full_text[sp.start : sp.end], orig_rpr, deleted=True))
                ins_el = revisions.make_revision_el("ins")
                ins_el.append(em_run)
                revisions.own_del_nodes.add(del_el)
                revisions.own_ins_nodes.add(ins_el)
                replacement.append(del_el)
                replacement.append(ins_el)
            else:
                replacement.append(em_run)
            replacement.extend(post_nodes)

            converted += 1
            cursor = sp.end

        tail_nodes, m_idx = _emit_plain_with_markers(run_slices, markers, m_idx, cursor, len(full_text))
        replacement.extend(tail_nodes)
        while m_idx < len(markers):
            replacement.append(markers[m_idx].element)
            m_idx += 1

        insert_pos = list(scope).index(seg_nodes[0])
        for node in seg_nodes:
            scope.remove(node)
        for offset_idx, node in enumerate(replacement):
            scope.insert(insert_pos + offset_idx, node)

    return converted


def _has_ancestor_in(el: etree._Element, tags: frozenset[str]) -> bool:
    cur = el.getparent()
    while cur is not None:
        if cur.tag in tags:
            return True
        cur = cur.getparent()
    return False


def _is_inside_protected_revision(el: etree._Element, revisions: _RevisionTracker) -> bool:
    cur = el.getparent()
    while cur is not None:
        if cur.tag in _PR_CHANGE_TAGS or cur.tag == wq("del"):
            return True
        if cur.tag == wq("ins") and cur not in revisions.own_ins_nodes:
            return True
        cur = cur.getparent()
    return False


def _rescale_equation_layout_table(
    tbl: etree._Element,
    doc_root: etree._Element,
    contract: StyleContract,
    revisions: _RevisionTracker,
) -> None:
    if revisions.enabled:
        revisions.snapshot_tblpr(tbl)
        for tc in tbl.findall(f"./{wq('tr')}/{wq('tc')}"):
            revisions.snapshot_tcpr(tc)

    total_dxa = (
        section_content_width_dxa_for_table(tbl, doc_root, contract)
        if doc_root.tag == wq("document")
        else contract.page.content_width_dxa
    )
    num_dxa = cm_to_dxa(contract.equation_num_width_cm)
    eq_dxa = max(total_dxa - num_dxa, 1000)
    widths = (eq_dxa, total_dxa - eq_dxa)

    tblpr = get_or_add(tbl, wq("tblPr"), insert_first=True)
    tblw = get_or_add(tblpr, wq("tblW"))
    tblw.set(wq("w"), str(total_dxa))
    tblw.set(wq("type"), "dxa")
    layout = get_or_add(tblpr, wq("tblLayout"))
    layout.set(wq("type"), "fixed")

    tbl_grid = tbl.find(wq("tblGrid"))
    if tbl_grid is None:
        tbl_grid = etree.Element(wq("tblGrid"))
        tblpr.addnext(tbl_grid)
    for gc in list(tbl_grid):
        tbl_grid.remove(gc)
    for w_dxa in widths:
        gc = etree.SubElement(tbl_grid, wq("gridCol"))
        gc.set(wq("w"), str(w_dxa))

    row = tbl.find(wq("tr"))
    if row is not None:
        for tc, w_dxa in zip(row.findall(wq("tc")), widths):
            tcpr = get_or_add(tc, wq("tcPr"), insert_first=True)
            tcw = get_or_add(tcpr, wq("tcW"), insert_first=True)
            tcw.set(wq("w"), str(w_dxa))
            tcw.set(wq("type"), "dxa")


def _normalize_tables(
    doc_root: etree._Element,
    contract: StyleContract,
    revisions: _RevisionTracker,
) -> int:
    converted = 0
    for tbl in doc_root.findall(f".//{wq('tbl')}"):
        if _has_ancestor_in(tbl, _REVISION_ANCESTOR_TAGS):
            continue
        if is_equation_layout_table(tbl):
            _rescale_equation_layout_table(tbl, doc_root, contract, revisions)
            continue
        before = etree.tostring(tbl, method="c14n2")
        if revisions.enabled:
            revisions.snapshot_tblpr(tbl)
            for tr in tbl.findall(wq("tr")):
                for tc in tr.findall(wq("tc")):
                    revisions.snapshot_tcpr(tc)
                    for p in tc.findall(wq("p")):
                        revisions.snapshot_ppr(p)
                        for r in p.findall(wq("r")):
                            revisions.snapshot_rpr(r)
        apply_booktabs_to_table(tbl, contract)
        after = etree.tostring(tbl, method="c14n2")
        if after != before:
            converted += 1
    return converted


def _normalize_all_omath(
    doc_root: etree._Element,
    contract: StyleContract,
    revisions: _RevisionTracker,
    *,
    preserve_existing_color: bool = False,
) -> int:
    count = 0
    for omath in doc_root.findall(f".//{mq('oMath')}"):
        if _is_inside_protected_revision(omath, revisions):
            continue
        before = etree.tostring(omath, method="c14n2")
        normalize_omath_element(
            omath,
            contract.fonts,
            color_hex=contract.text_color_hex,
            size_pt=contract.body_size_pt,
            preserve_existing_color=preserve_existing_color,
        )
        after = etree.tostring(omath, method="c14n2")
        if after != before:
            count += 1

    for omp in doc_root.findall(f".//{mq('oMathPara')}"):
        parent = omp.getparent()
        if parent is not None and parent.tag == wq("p"):
            revisions.snapshot_ppr(parent)
        elif parent is not None and parent in revisions.own_ins_nodes:
            grandparent = parent.getparent()
            if grandparent is not None and grandparent.tag == wq("p"):
                revisions.snapshot_ppr(grandparent)

    normalize_display_math_spacing(doc_root)
    return count


def _snapshot_container_owner(parent: etree._Element, revisions: _RevisionTracker) -> None:
    owner = parent.getparent()
    if owner is None:
        return
    if parent.tag == wq("rPr"):
        if owner.tag == wq("r"):
            revisions.snapshot_rpr(owner)
        elif owner.tag == wq("pPr"):
            p = owner.getparent()
            if p is not None and p.tag == wq("p"):
                revisions.snapshot_ppr(p)
    elif parent.tag == wq("pPr") and owner.tag == wq("p"):
        revisions.snapshot_ppr(owner)
    elif parent.tag == wq("tcPr") and owner.tag == wq("tc"):
        revisions.snapshot_tcpr(owner)
    elif parent.tag == wq("tblPr") and owner.tag == wq("tbl"):
        revisions.snapshot_tblpr(owner)


def _sweep_monochrome_document(
    doc_root: etree._Element,
    color_hex: str,
    revisions: _RevisionTracker,
) -> None:
    target_hex = color_hex.upper()

    for tag in (wq("shd"), wq("highlight")):
        for el in list(doc_root.findall(f".//{tag}")):
            if _has_ancestor_in(el, _REVISION_ANCESTOR_TAGS):
                continue
            parent = el.getparent()
            if parent is None:
                continue
            _snapshot_container_owner(parent, revisions)
            parent.remove(el)
            if parent.tag == wq("rPr") and parent.getparent() is not None and parent.getparent().tag == wq("pPr"):
                if len(parent) == 0 and not parent.attrib:
                    parent.getparent().remove(parent)

    for col in doc_root.findall(f".//{wq('color')}"):
        if _has_ancestor_in(col, _REVISION_ANCESTOR_TAGS):
            continue
        needs_change = (
            (col.get(wq("val")) or "").upper() != target_hex
            or wq("themeColor") in col.attrib
            or wq("themeShade") in col.attrib
            or wq("themeTint") in col.attrib
        )
        if not needs_change:
            continue
        parent = col.getparent()
        if parent is not None:
            _snapshot_container_owner(parent, revisions)
        col.set(wq("val"), target_hex)
        col.attrib.pop(wq("themeColor"), None)
        col.attrib.pop(wq("themeShade"), None)
        col.attrib.pop(wq("themeTint"), None)

    for bdr_grp in ("tblBorders", "tcBorders", "pBdr", "pgBorders"):
        for grp in doc_root.findall(f".//{wq(bdr_grp)}"):
            if _has_ancestor_in(grp, _REVISION_ANCESTOR_TAGS):
                continue
            parent = grp.getparent()
            for edge in grp:
                val = edge.get(wq("val"))
                if val and val not in ("nil", "none"):
                    needs_change = (
                        (edge.get(wq("color")) or "").upper() != target_hex
                        or wq("themeColor") in edge.attrib
                        or wq("themeShade") in edge.attrib
                        or wq("themeTint") in edge.attrib
                    )
                    if not needs_change:
                        continue
                    if parent is not None:
                        if bdr_grp == "pgBorders" and parent.tag == wq("sectPr"):
                            revisions.snapshot_sectpr(parent)
                        else:
                            _snapshot_container_owner(parent, revisions)
                    edge.set(wq("color"), target_hex)
                    edge.attrib.pop(wq("themeColor"), None)
                    edge.attrib.pop(wq("themeShade"), None)
                    edge.attrib.pop(wq("themeTint"), None)


def remediate_docx(options: RemediateOptions) -> dict[str, object]:
    if not options.input_docx.exists():
        raise FileNotFoundError(f"Input .docx does not exist: {options.input_docx}")

    is_surgical = options.surgical
    keep_layout = is_surgical or options.preserve_source_layout
    if options.contract_path is not None:
        contract = load_contract(preset=options.preset, contract_path=options.contract_path)
    elif keep_layout:
        contract = extract_contract(options.input_docx)
    else:
        contract = load_contract(preset=options.preset)
    contract.validate()

    eff_mono = False if is_surgical else options.enforce_monochrome
    eff_tables = False if is_surgical else options.normalize_tables
    eff_headings = False if is_surgical else options.normalize_headings

    enforce_mono = eff_mono and contract.monochrome
    if not eff_mono:
        qa_contract = dataclasses.replace(
            contract,
            monochrome=False,
            booktabs=dataclasses.replace(contract.booktabs, forbid_shading=False),
        )
    else:
        qa_contract = contract

    disabled_rules: set[str] = set()
    if not eff_tables:
        disabled_rules.update({"BOOKTABS_RULES", "BOOKTABS_WIDTH_EXACT"})
    if not options.convert_latex_math:
        disabled_rules.add("TEXT_ZERO_STRAY_MARKDOWN")
    if not eff_headings:
        disabled_rules.add("STYLE_REAL_HEADINGS")
    if is_surgical:
        disabled_rules.add("STYLE_DIRECT_FMT_RATIO")

    headings_promoted = 0
    direct_rpr_cleaned = 0
    tables_converted = 0
    latex_converted = 0
    markdown_converted = 0
    omath_normalized = 0
    revisions_added = 0

    options.output_docx.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=".memo_docx_remediate_",
        suffix=".docx",
        dir=str(options.output_docx.parent),
    )
    os.close(fd)
    tmp_out = Path(tmp_name)

    try:
        with unpacked_docx(options.input_docx) as staging:
            word_dir = staging / "word"
            styles_file = word_dir / "styles.xml"
            if styles_file.exists() and not is_surgical:
                styles_root = parse_xml_bytes(styles_file.read_bytes())
                ensure_style_definitions(styles_root, qa_contract)
                styles_file.write_bytes(serialize_xml(styles_root))

            settings_file = word_dir / "settings.xml"
            if settings_file.exists():
                settings_root = parse_xml_bytes(settings_file.read_bytes())
                ensure_settings_update_fields(settings_root)
                settings_file.write_bytes(serialize_xml(settings_root))

            doc_file = word_dir / "document.xml"
            doc_root = parse_xml_bytes(doc_file.read_bytes())
            body = doc_root.find(wq("body"))
            if body is None:
                raise ValueError(f"Malformed .docx missing w:body: {options.input_docx}")

            comments_file = word_dir / "comments.xml"
            footnotes_file = word_dir / "footnotes.xml"
            endnotes_file = word_dir / "endnotes.xml"
            comments_root = parse_xml_bytes(comments_file.read_bytes()) if comments_file.exists() else None
            footnotes_root = parse_xml_bytes(footnotes_file.read_bytes()) if footnotes_file.exists() else None
            endnotes_root = parse_xml_bytes(endnotes_file.read_bytes()) if endnotes_file.exists() else None

            header_footer_parts: list[tuple[Path, etree._Element]] = [
                (part_path, parse_xml_bytes(part_path.read_bytes()))
                for pattern in ("header*.xml", "footer*.xml")
                for part_path in sorted(word_dir.glob(pattern))
            ]

            extra_roots: list[etree._Element] = [
                r for r in (comments_root, footnotes_root, endnotes_root) if r is not None
            ]
            extra_roots.extend(part_root for _, part_root in header_footer_parts)

            revisions = _RevisionTracker(
                doc_root,
                enabled=options.redline,
                author=options.author,
                extra_roots=extra_roots,
            )

            if not keep_layout:
                for sect_pr in doc_root.findall(f".//{wq('sectPr')}"):
                    if _has_ancestor_in(sect_pr, _REVISION_ANCESTOR_TAGS):
                        continue
                    revisions.snapshot_sectpr(sect_pr)
                    apply_page_geometry(sect_pr, contract, preserve_orientation=True)

            if options.convert_latex_math:
                latex_converted += _convert_raw_latex_in_document(doc_root, revisions)
                markdown_converted += _convert_stray_markdown_in_document(
                    doc_root,
                    revisions,
                    strip_colors_and_shading=enforce_mono,
                )

            if eff_headings:
                promoted, heading_rpr = _normalize_headings(
                    body,
                    contract,
                    revisions,
                    strip_colors_and_shading=enforce_mono,
                )
                headings_promoted += promoted
                direct_rpr_cleaned += heading_rpr

            if not is_surgical:
                direct_rpr_cleaned += _clean_body_direct_formatting(
                    body,
                    contract,
                    revisions,
                    skip_pseudo_headings=not eff_headings,
                    strip_colors_and_shading=enforce_mono,
                )

            if eff_tables:
                tables_converted += _normalize_tables(doc_root, qa_contract, revisions)

            omath_normalized += _normalize_all_omath(
                doc_root,
                contract,
                revisions,
                preserve_existing_color=not enforce_mono,
            )

            if enforce_mono:
                _sweep_monochrome_document(doc_root, contract.text_color_hex, revisions)

            note_parts: list[tuple[Path, etree._Element]] = []
            for note_path, note_root in ((footnotes_file, footnotes_root), (endnotes_file, endnotes_root)):
                if note_root is None:
                    continue
                if options.convert_latex_math:
                    latex_converted += _convert_raw_latex_in_document(note_root, revisions)
                    markdown_converted += _convert_stray_markdown_in_document(
                        note_root,
                        revisions,
                        strip_colors_and_shading=enforce_mono,
                    )
                if not is_surgical:
                    direct_rpr_cleaned += _clean_body_direct_formatting(
                        note_root,
                        contract,
                        revisions,
                        skip_pseudo_headings=False,
                        strip_colors_and_shading=enforce_mono,
                    )
                omath_normalized += _normalize_all_omath(
                    note_root,
                    contract,
                    revisions,
                    preserve_existing_color=not enforce_mono,
                )
                if enforce_mono:
                    _sweep_monochrome_document(note_root, contract.text_color_hex, revisions)
                note_parts.append((note_path, note_root))

            revisions.finalize_property_changes()
            revisions_added = revisions.revisions_added
            doc_file.write_bytes(serialize_xml(doc_root))
            for note_path, note_root in note_parts:
                note_path.write_bytes(serialize_xml(note_root))

            if enforce_mono:
                for part_path, part_root in header_footer_parts:
                    sweep_monochrome_part(part_root, contract.text_color_hex)
                    part_path.write_bytes(serialize_xml(part_root))

            pack_docx_atomic(staging, tmp_out)

        qa_dict: dict[str, object] | None = None
        if options.run_qa:
            qa_report = validate_docx(
                tmp_out,
                qa_contract,
                original_docx=options.input_docx,
                disabled_rules=disabled_rules,
                target_label=str(options.output_docx),
            )
            qa_dict = qa_report.to_dict()
            if not qa_report.passed:
                raise QaValidationError(qa_report)

        os.replace(tmp_out, options.output_docx)
    finally:
        tmp_out.unlink(missing_ok=True)

    return {
        "headings_promoted": headings_promoted,
        "direct_rpr_cleaned": direct_rpr_cleaned,
        "tables_converted": tables_converted,
        "latex_converted": latex_converted,
        "markdown_converted": markdown_converted,
        "omath_normalized": omath_normalized,
        "revisions_added": revisions_added,
        "redline": options.redline,
        "qa": qa_dict,
    }
