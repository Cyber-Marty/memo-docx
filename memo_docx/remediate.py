"""Lossless OOXML remediation with optional Word Tracked Changes (--redline)."""

from __future__ import annotations

import copy
import re
import subprocess
import tempfile
import zipfile
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Iterable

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
    serialize_xml,
    sweep_monochrome_part,
    unpacked_docx,
    wq,
    xmlq,
)
from memo_docx.pandoc_runner import get_pandoc_binary
from memo_docx.presets import load_contract
from memo_docx.qa import QaValidationError, validate_docx

etree.register_namespace("w", W_NS)
etree.register_namespace("m", M_NS)
etree.register_namespace("r", R_NS)

_BODY_STYLE_IDS = frozenset({None, "Normal", "BodyText", "FirstParagraph", "Compact"})
_HEADING_STYLE_IDS = frozenset({"Heading1", "Heading2", "Heading3"})
_CODE_STYLE_IDS = frozenset({"SourceCode", "Code", "VerbatimChar", "CodeChar"})
_BORDER_PRESERVE_STYLES = frozenset({"Title", "Abstract", "Heading1", "SourceCode"})
_DIRECT_RPR_STRIP_TAGS = frozenset(
    {wq("rFonts"), wq("sz"), wq("szCs"), wq("color"), wq("shd"), wq("highlight")}
)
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

_LATEX_CMD_RE = re.compile(r"\\[A-Za-z]+")
_MATH_OP_RE = re.compile(r"[=<>≤≥≠≈±×÷∈∉⊂⊆∪∩→⇒↔∞]")
_BIN_EXPR_RE = re.compile(r"[A-Za-z0-9)\]}]\s*[+\-*/]\s*[A-Za-z0-9(\\[{]")
_GREEK_OR_MATH_UNICODE_RE = re.compile(r"[\u0370-\u03ff\u2200-\u22ff]")
_SINGLE_VAR_OR_FN_RE = re.compile(r"^[A-Za-z](?:'|\([A-Za-z0-9,\s|]+\))?$")
_CURRENCY_PROSE_RE = re.compile(r"^\d[\d,]*(?:\.\d+)?[kKmMbBtT]?\s+[A-Za-z]{2,}")
_THREE_WORDS_RE = re.compile(r"\b[a-z]{3,}\s+[a-z]{3,}\s+[a-z]{3,}\b")
_CURRENCY_PREFIX_RE = re.compile(r"(?:US|HK|AU|CA|NZ|NT|SG|S)$", re.IGNORECASE)


@dataclass(frozen=True)
class _LatexSpan:
    start: int
    end: int
    latex: str
    display: bool


@dataclass
class _RunSlice:
    start: int
    end: int
    run: etree._Element
    text: str


class _RevisionTracker:
    """Allocates non-colliding revision IDs and emits valid OOXML tracked changes."""

    def __init__(self, doc_root: etree._Element, *, enabled: bool, author: str) -> None:
        self.enabled = enabled
        self.author = author
        self.date_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        self.revisions_added = 0
        self._next_id = self._scan_max_id(doc_root) + 1
        self._ppr_before: dict[int, tuple[etree._Element, etree._Element | None]] = {}
        self._rpr_before: dict[int, tuple[etree._Element, etree._Element | None]] = {}
        self._preexisting_ppr_change: set[int] = {
            id(p) for p in doc_root.findall(f".//{wq('p')}") if p.find(f"{wq('pPr')}/{wq('pPrChange')}") is not None
        }
        self._preexisting_rpr_change: set[int] = {
            id(r) for r in doc_root.findall(f".//{wq('r')}") if r.find(f"{wq('rPr')}/{wq('rPrChange')}") is not None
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
        key = id(p)
        if key in self._ppr_before or key in self._preexisting_ppr_change:
            return
        ppr = p.find(wq("pPr"))
        if ppr is None:
            self._ppr_before[key] = (p, None)
        else:
            snap = copy.deepcopy(ppr)
            for forbidden in (wq("pPrChange"), wq("sectPr")):
                for child in list(snap.findall(forbidden)):
                    snap.remove(child)
            self._ppr_before[key] = (p, snap)

    def snapshot_rpr(self, r: etree._Element) -> None:
        if not self.enabled:
            return
        key = id(r)
        if key in self._rpr_before or key in self._preexisting_rpr_change:
            return
        rpr = r.find(wq("rPr"))
        if rpr is None:
            self._rpr_before[key] = (r, None)
        else:
            snap = copy.deepcopy(rpr)
            for child in list(snap.findall(wq("rPrChange"))):
                snap.remove(child)
            self._rpr_before[key] = (r, snap)

    def finalize_property_changes(self) -> None:
        if not self.enabled:
            return

        for p, before_ppr in self._ppr_before.values():
            if p.getparent() is None:
                continue
            current_ppr = p.find(wq("pPr"))
            if _xml_props_equal(before_ppr, current_ppr, ignore_tags=(wq("pPrChange"), wq("sectPr"))):
                continue
            ppr = get_or_add(p, wq("pPr"), insert_first=True)
            change = self.make_revision_el("pPrChange")
            change.append(copy.deepcopy(before_ppr) if before_ppr is not None else etree.Element(wq("pPr")))
            ppr.append(change)

        for r, before_rpr in self._rpr_before.values():
            if r.getparent() is None:
                continue
            current_rpr = r.find(wq("rPr"))
            if _xml_props_equal(before_rpr, current_rpr, ignore_tags=(wq("rPrChange"),)):
                continue
            rpr = get_or_add(r, wq("rPr"), insert_first=True)
            change = self.make_revision_el("rPrChange")
            change.append(copy.deepcopy(before_rpr) if before_rpr is not None else etree.Element(wq("rPr")))
            rpr.append(change)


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
    for child in p:
        if child.tag == wq("del"):
            continue
        if child.tag == wq("r"):
            for t in child.findall(wq("t")):
                if t.text:
                    parts.append(t.text)
        elif child.tag in (wq("ins"), wq("hyperlink")):
            for t in child.findall(f".//{wq('t')}"):
                if t.text:
                    parts.append(t.text)
    return "".join(parts)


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
    if p.find(f".//{mq('oMath')}") is not None or p.find(f".//{mq('oMathPara')}") is not None:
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
        for r in p.findall(wq("r"))
        if "".join(t.text or "" for t in r.findall(wq("t"))).strip()
    ]
    if not text_runs:
        return None

    ppr_rpr = p.find(f"{wq('pPr')}/{wq('rPr')}")
    p_bold = _is_bool_prop_on(ppr_rpr, "b")
    all_bold = all(_is_bool_prop_on(r.find(wq("rPr")), "b") or p_bold for r in text_runs)
    if not all_bold:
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
) -> list[etree._Element]:
    to_remove = [child for child in list(rpr) if child.tag in _DIRECT_RPR_STRIP_TAGS]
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
) -> bool:
    if _get_r_style(r) in _CODE_STYLE_IDS:
        return False
    rpr = r.find(wq("rPr"))
    if rpr is None:
        return False

    to_remove = _collect_rpr_overrides(rpr, strip_redundant_bold=strip_redundant_bold)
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
) -> None:
    ppr = p.find(wq("pPr"))
    if ppr is None:
        return
    rpr = ppr.find(wq("rPr"))
    if rpr is None:
        return

    to_remove = _collect_rpr_overrides(rpr, strip_redundant_bold=strip_redundant_bold)
    if not to_remove:
        return

    revisions.snapshot_ppr(p)
    for child in to_remove:
        if child.getparent() is rpr:
            rpr.remove(child)
    if len(rpr) == 0 and not rpr.attrib:
        ppr.remove(rpr)


def _iter_editable_runs(p: etree._Element) -> Iterable[etree._Element]:
    """Yield direct w:r children and runs inside w:hyperlink, skipping w:del and w:ins."""
    for child in p:
        if child.tag == wq("r"):
            yield child
        elif child.tag == wq("hyperlink"):
            for hchild in child:
                if hchild.tag == wq("r"):
                    yield hchild


def _normalize_headings(
    body: etree._Element,
    contract: StyleContract,
    revisions: _RevisionTracker,
) -> tuple[int, int]:
    promoted = 0
    rpr_cleaned = 0

    for p in body.findall(wq("p")):
        target_heading = _detect_pseudo_heading(p, contract)
        if target_heading is not None:
            revisions.snapshot_ppr(p)
            ppr = get_or_add(p, wq("pPr"), insert_first=True)
            ps = get_or_add(ppr, wq("pStyle"), insert_first=True)
            ps.set(wq("val"), target_heading)
            for tag in (wq("shd"), wq("pBdr"), wq("spacing"), wq("outlineLvl")):
                for child in list(ppr.findall(tag)):
                    ppr.remove(child)
            promoted += 1

        style_id = _get_p_style(p)
        if style_id in _HEADING_STYLE_IDS:
            spec = _heading_spec_for(style_id, contract)
            ppr = p.find(wq("pPr"))
            if ppr is not None:
                extra = [
                    child
                    for tag in (wq("shd"), wq("pBdr"))
                    for child in ppr.findall(tag)
                ]
                if extra:
                    revisions.snapshot_ppr(p)
                    for child in extra:
                        ppr.remove(child)
            _strip_ppr_rpr_overrides(p, revisions, strip_redundant_bold=spec.bold)
            for run in _iter_editable_runs(p):
                if _strip_run_direct_overrides(run, revisions, strip_redundant_bold=spec.bold):
                    rpr_cleaned += 1

    return promoted, rpr_cleaned


def _clean_body_direct_formatting(
    body: etree._Element,
    revisions: _RevisionTracker,
) -> int:
    rpr_cleaned = 0
    for p in body.findall(wq("p")):
        style_id = _get_p_style(p)
        if style_id not in _BODY_STYLE_IDS:
            continue

        ppr = p.find(wq("pPr"))
        if ppr is not None and style_id not in _BORDER_PRESERVE_STYLES:
            redundant_ppr = [
                child
                for tag in (wq("shd"), wq("pBdr"))
                for child in ppr.findall(tag)
            ]
            if redundant_ppr:
                revisions.snapshot_ppr(p)
                for child in redundant_ppr:
                    ppr.remove(child)

        _strip_ppr_rpr_overrides(p, revisions)
        for run in _iter_editable_runs(p):
            if _strip_run_direct_overrides(run, revisions):
                rpr_cleaned += 1

        ppr_after = p.find(wq("pPr"))
        if ppr_after is not None and len(ppr_after) == 0 and not ppr_after.attrib and not revisions.enabled:
            p.remove(ppr_after)

    return rpr_cleaned


def _is_plausible_inline_latex(expr: str) -> bool:
    s = expr.strip()
    if not s or len(s) > 300 or "\n" in s:
        return False
    if _CURRENCY_PROSE_RE.match(s):
        return False

    has_cmd = bool(_LATEX_CMD_RE.search(s))
    if not has_cmd and _THREE_WORDS_RE.search(s):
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
    """Locate display $$...$$ and inline $...$ LaTeX spans without matching currency."""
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
    """Convert unique (latex, is_display) expressions into OOXML OMML via one Pandoc call."""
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


def _emit_plain_slices(
    run_slices: list[_RunSlice],
    start: int,
    end: int,
) -> list[etree._Element]:
    out: list[etree._Element] = []
    if start >= end:
        return out
    for rs in run_slices:
        ov_s = max(start, rs.start)
        ov_e = min(end, rs.end)
        if ov_s < ov_e:
            chunk = rs.text[ov_s - rs.start : ov_e - rs.start]
            out.append(_make_text_run(chunk, rs.run.find(wq("rPr"))))
    return out


def _convert_raw_latex_in_document(
    doc_root: etree._Element,
    revisions: _RevisionTracker,
) -> int:
    pending: list[tuple[etree._Element, list[_RunSlice], list[_LatexSpan]]] = []
    batch_keys: list[tuple[str, bool]] = []

    for p in doc_root.findall(f".//{wq('p')}"):
        if _get_p_style(p) in _CODE_STYLE_IDS:
            continue

        segment: list[etree._Element] = []

        def _flush_segment() -> None:
            if not segment:
                return
            slices: list[_RunSlice] = []
            offset = 0
            for run in segment:
                txt = "".join(t.text or "" for t in run.findall(wq("t")))
                slices.append(_RunSlice(start=offset, end=offset + len(txt), run=run, text=txt))
                offset += len(txt)
            full_text = "".join(s.text for s in slices)
            spans = find_latex_spans(full_text)
            if spans:
                pending.append((p, slices, spans))
                for sp in spans:
                    batch_keys.append((sp.latex, sp.display))
            segment.clear()

        for child in list(p):
            if _is_plain_text_run(child):
                segment.append(child)
            else:
                _flush_segment()
        _flush_segment()

    if not pending:
        return 0

    omml_map = _convert_latex_batch(batch_keys)
    converted = 0

    for p, run_slices, spans in pending:
        valid_spans = [sp for sp in spans if (sp.latex, sp.display) in omml_map]
        if not valid_spans:
            continue

        full_text = "".join(rs.text for rs in run_slices)
        replacement: list[etree._Element] = []
        cursor = 0
        has_display = False

        for sp in valid_spans:
            replacement.extend(_emit_plain_slices(run_slices, cursor, sp.start))
            omml = copy.deepcopy(omml_map[(sp.latex, sp.display)])
            if sp.display:
                has_display = True

            if revisions.enabled:
                orig_rpr = None
                for rs in run_slices:
                    if rs.end > sp.start:
                        orig_rpr = rs.run.find(wq("rPr"))
                        break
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

            converted += 1
            cursor = sp.end

        replacement.extend(_emit_plain_slices(run_slices, cursor, len(full_text)))

        insert_pos = list(p).index(run_slices[0].run)
        for rs in run_slices:
            p.remove(rs.run)
        for offset_idx, node in enumerate(replacement):
            p.insert(insert_pos + offset_idx, node)

        if has_display:
            revisions.snapshot_ppr(p)
            ppr = get_or_add(p, wq("pPr"), insert_first=True)
            sp_el = get_or_add(ppr, wq("spacing"))
            sp_el.set(wq("line"), "240")
            sp_el.set(wq("lineRule"), "auto")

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


def _rescale_equation_layout_table(tbl: etree._Element, contract: StyleContract) -> None:
    """Align a borderless 1x2 equation layout table's grid widths to the contract content width."""
    total_dxa = contract.page.content_width_dxa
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
        if is_equation_layout_table(tbl):
            _rescale_equation_layout_table(tbl, contract)
            continue
        before = etree.tostring(tbl, method="c14n2")
        if revisions.enabled:
            for p in tbl.findall(f".//{wq('p')}"):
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
                ppr = get_or_add(grandparent, wq("pPr"), insert_first=True)
                sp = get_or_add(ppr, wq("spacing"))
                sp.set(wq("line"), "240")
                sp.set(wq("lineRule"), "auto")

    normalize_display_math_spacing(doc_root)
    return count


def _sweep_monochrome_document(
    doc_root: etree._Element,
    color_hex: str,
    revisions: _RevisionTracker,
) -> None:
    """Monochrome sweep for document.xml that leaves revision subtrees intact."""
    target_hex = color_hex.upper()

    for tag in (wq("shd"), wq("highlight")):
        for el in list(doc_root.findall(f".//{tag}")):
            if _has_ancestor_in(el, _REVISION_ANCESTOR_TAGS):
                continue
            parent = el.getparent()
            if parent is None:
                continue
            owner = parent.getparent()
            if parent.tag == wq("rPr") and owner is not None and owner.tag == wq("r"):
                revisions.snapshot_rpr(owner)
            elif parent.tag == wq("pPr") and owner is not None and owner.tag == wq("p"):
                revisions.snapshot_ppr(owner)
            parent.remove(el)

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
            owner = parent.getparent()
            if parent.tag == wq("rPr") and owner is not None and owner.tag == wq("r"):
                revisions.snapshot_rpr(owner)
        col.set(wq("val"), target_hex)
        col.attrib.pop(wq("themeColor"), None)
        col.attrib.pop(wq("themeShade"), None)
        col.attrib.pop(wq("themeTint"), None)

    for bdr_grp in ("tblBorders", "tcBorders", "pBdr"):
        for grp in doc_root.findall(f".//{wq(bdr_grp)}"):
            if _has_ancestor_in(grp, _REVISION_ANCESTOR_TAGS):
                continue
            for edge in grp:
                val = edge.get(wq("val"))
                if val and val not in ("nil", "none"):
                    edge.set(wq("color"), target_hex)
                    edge.attrib.pop(wq("themeColor"), None)


def _sweep_monochrome_header_footer(part_root: etree._Element, color_hex: str) -> None:
    sweep_monochrome_part(part_root, color_hex)
    for hl in list(part_root.findall(f".//{wq('highlight')}")):
        parent = hl.getparent()
        if parent is not None:
            parent.remove(hl)


def remediate_docx(options: RemediateOptions) -> dict[str, object]:
    """Losslessly remediate an existing .docx against a StyleContract."""
    if not options.input_docx.exists():
        raise FileNotFoundError(f"Input .docx does not exist: {options.input_docx}")

    contract = load_contract(preset=options.preset, contract_path=options.contract_path)
    contract.validate()

    headings_promoted = 0
    direct_rpr_cleaned = 0
    tables_converted = 0
    latex_converted = 0
    omath_normalized = 0
    revisions_added = 0

    with unpacked_docx(options.input_docx) as staging:
        styles_file = staging / "word" / "styles.xml"
        if styles_file.exists():
            styles_root = parse_xml_bytes(styles_file.read_bytes())
            ensure_style_definitions(styles_root, contract)
            styles_file.write_bytes(serialize_xml(styles_root))

        settings_file = staging / "word" / "settings.xml"
        if settings_file.exists():
            settings_root = parse_xml_bytes(settings_file.read_bytes())
            ensure_settings_update_fields(settings_root)
            settings_file.write_bytes(serialize_xml(settings_root))

        doc_file = staging / "word" / "document.xml"
        doc_root = parse_xml_bytes(doc_file.read_bytes())
        body = doc_root.find(wq("body"))
        if body is None:
            raise ValueError(f"Malformed .docx missing w:body: {options.input_docx}")

        revisions = _RevisionTracker(doc_root, enabled=options.redline, author=options.author)

        for sect_pr in doc_root.findall(f".//{wq('sectPr')}"):
            apply_page_geometry(sect_pr, contract)

        if options.normalize_headings:
            promoted, heading_rpr = _normalize_headings(body, contract, revisions)
            headings_promoted += promoted
            direct_rpr_cleaned += heading_rpr

        if options.convert_latex_math:
            latex_converted += _convert_raw_latex_in_document(doc_root, revisions)

        direct_rpr_cleaned += _clean_body_direct_formatting(body, revisions)

        if options.normalize_tables:
            tables_converted += _normalize_tables(doc_root, contract, revisions)

        omath_normalized += _normalize_all_omath(doc_root, contract, revisions)

        if options.enforce_monochrome and contract.monochrome:
            _sweep_monochrome_document(doc_root, contract.text_color_hex, revisions)

        revisions.finalize_property_changes()
        revisions_added = revisions.revisions_added
        doc_file.write_bytes(serialize_xml(doc_root))

        if options.enforce_monochrome and contract.monochrome:
            word_dir = staging / "word"
            for pattern in ("header*.xml", "footer*.xml"):
                for part_path in sorted(word_dir.glob(pattern)):
                    part_root = parse_xml_bytes(part_path.read_bytes())
                    _sweep_monochrome_header_footer(part_root, contract.text_color_hex)
                    part_path.write_bytes(serialize_xml(part_root))

        pack_docx_atomic(staging, options.output_docx)

    qa_dict: dict[str, object] | None = None
    if options.run_qa:
        qa_report = validate_docx(
            options.output_docx,
            contract,
            original_docx=options.input_docx,
        )
        qa_dict = qa_report.to_dict()
        if not qa_report.passed:
            raise QaValidationError(qa_report)

    return {
        "headings_promoted": headings_promoted,
        "direct_rpr_cleaned": direct_rpr_cleaned,
        "tables_converted": tables_converted,
        "latex_converted": latex_converted,
        "omath_normalized": omath_normalized,
        "revisions_added": revisions_added,
        "redline": options.redline,
        "qa": qa_dict,
    }
