"""Academic OOXML post-processing for Pandoc-compiled .docx documents."""

from __future__ import annotations

import copy
import re
from pathlib import Path

from lxml import etree

from memo_docx.models import StyleContract, cm_to_dxa
from memo_docx.ooxml import (
    PKG_REL_NS,
    apply_booktabs_to_table,
    apply_page_geometry,
    build_bookmark_pair,
    build_complex_field_runs,
    ensure_settings_update_fields,
    ensure_style_definitions,
    get_or_add,
    is_equation_layout_table,
    mq,
    normalize_display_math_spacing,
    normalize_omath_element,
    pack_docx_atomic,
    parse_xml_bytes,
    rq,
    serialize_xml,
    set_p_spacing,
    set_run_props,
    sweep_monochrome_part,
    unpacked_docx,
    wq,
    xmlq,
)

_EQ_START_RE = re.compile(r"^\[\[MEMO_EQ_START:([^\]]+)\]\]$")
_EQ_END_RE = re.compile(r"^\[\[MEMO_EQ_END\]\]$")

_TBL_MARKER_RE = re.compile(r"\[\[MEMO_TBL:([^\]]+)\]\]|\{#tbl:([^}]+)\}")
_FIG_MARKER_RE = re.compile(r"\[\[MEMO_FIG:([^\]]+)\]\]|\{#fig:([^}]+)\}")
_REF_MARKER_RE = re.compile(r"\[\[MEMO_REF:(eq|tbl|fig):([^\]]+)\]\]")

_ZH_TBL_PREFIX_RE = re.compile(r"^表\s*\d*\s*[:：.．]?\s*")
_EN_TBL_PREFIX_RE = re.compile(r"^Table\s+\d+\s*[:.]?\s*", flags=re.IGNORECASE)
_ZH_FIG_PREFIX_RE = re.compile(r"^图\s*\d*\s*[:：.．]?\s*")
_EN_FIG_PREFIX_RE = re.compile(r"^(?:Figure|Fig\.)\s+\d+\s*[:.]?\s*", flags=re.IGNORECASE)

_CJK_RE = re.compile(r"[\u4e00-\u9fff]")

_REDUNDANT_RPR_TAGS = frozenset(
    {
        wq("rFonts"),
        wq("sz"),
        wq("szCs"),
        wq("color"),
        wq("shd"),
        wq("highlight"),
    }
)

_FRONT_MATTER_STYLES = frozenset(
    {
        "Title",
        "Subtitle",
        "Author",
        "Date",
        "MemoMeta",
        "Abstract",
        "TableNote",
    }
)


class _BookmarkRegistry:
    """Allocates collision-free Word bookmark IDs/names and tracks cached cross-reference labels."""

    def __init__(self, doc_root: etree._Element) -> None:
        max_id = 0
        used_names: set[str] = set()
        for bm in doc_root.findall(f".//{wq('bookmarkStart')}"):
            raw_id = bm.get(wq("id"))
            if raw_id and raw_id.isdigit():
                max_id = max(max_id, int(raw_id))
            name = bm.get(wq("name"))
            if name:
                used_names.add(name)
        self._next_id = max_id + 1
        self._used_names = used_names
        self._entries: dict[tuple[str, str], tuple[str, str]] = {}

    @staticmethod
    def sanitize_name(kind: str, raw_id: str) -> str:
        cleaned = re.sub(r"[^A-Za-z0-9_]", "_", raw_id.strip())
        cleaned = re.sub(r"_+", "_", cleaned).strip("_") or "item"
        return f"{kind}_{cleaned}"[:40]

    def register(self, kind: str, raw_id: str, cached_label: str) -> tuple[int, str]:
        base = self.sanitize_name(kind, raw_id)
        name = base
        suffix = 2
        while name in self._used_names:
            tail = f"_{suffix}"
            name = f"{base[: 40 - len(tail)]}{tail}"
            suffix += 1
        self._used_names.add(name)
        bm_id = self._next_id
        self._next_id += 1
        self._entries[(kind, raw_id.strip())] = (name, cached_label)
        return bm_id, name

    def resolve(self, kind: str, raw_id: str) -> tuple[str, str]:
        key = (kind, raw_id.strip())
        if key in self._entries:
            return self._entries[key]
        fallback_prefix = {"eq": "Eq. (?)", "tbl": "Table ?", "fig": "Figure ?"}[kind]
        return self.sanitize_name(kind, raw_id), fallback_prefix


def _paragraph_text(p: etree._Element) -> str:
    return "".join(t.text or "" for t in p.findall(f".//{wq('t')}"))


def _paragraph_style(p: etree._Element) -> str | None:
    ppr = p.find(wq("pPr"))
    if ppr is None:
        return None
    ps = ppr.find(wq("pStyle"))
    return ps.get(wq("val")) if ps is not None else None


def _set_paragraph_style(p: etree._Element, style_id: str) -> etree._Element:
    ppr = get_or_add(p, wq("pPr"), insert_first=True)
    ps = get_or_add(ppr, wq("pStyle"), insert_first=True)
    ps.set(wq("val"), style_id)
    return ppr


def _make_text_run(text: str, rpr_template: etree._Element | None = None) -> etree._Element:
    r = etree.Element(wq("r"))
    if rpr_template is not None and len(rpr_template) > 0:
        r.append(copy.deepcopy(rpr_template))
    t = etree.SubElement(r, wq("t"))
    if text and (text[0].isspace() or text[-1].isspace()):
        t.set(xmlq("space"), "preserve")
    t.text = text
    return r


def _is_plain_text_run(el: etree._Element) -> bool:
    if el.tag != wq("r"):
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


def _rpr_key(run: etree._Element) -> bytes:
    rpr = run.find(wq("rPr"))
    return etree.tostring(rpr) if rpr is not None else b""


def _coalesce_adjacent_text_runs(p: etree._Element) -> None:
    """Merge consecutive plain text runs with identical rPr so markers split across runs stay intact."""
    children = list(p)
    idx = 0
    while idx < len(children) - 1:
        cur = children[idx]
        nxt = children[idx + 1]
        if _is_plain_text_run(cur) and _is_plain_text_run(nxt) and _rpr_key(cur) == _rpr_key(nxt):
            cur_ts = cur.findall(wq("t"))
            nxt_ts = nxt.findall(wq("t"))
            merged = "".join(t.text or "" for t in cur_ts) + "".join(t.text or "" for t in nxt_ts)
            for extra in cur_ts[1:]:
                cur.remove(extra)
            t0 = cur_ts[0]
            t0.text = merged
            if merged and (merged[0].isspace() or merged[-1].isspace()):
                t0.set(xmlq("space"), "preserve")
            p.remove(nxt)
            children.pop(idx + 1)
        else:
            idx += 1


def _strip_leading_regex_from_runs(p: etree._Element, pattern: re.Pattern[str]) -> None:
    """Strip a leading pattern from the leading text runs of a paragraph while keeping inline math/styles."""
    _coalesce_adjacent_text_runs(p)
    for child in list(p):
        if child.tag == wq("pPr"):
            continue
        if not _is_plain_text_run(child):
            break
        t = child.find(wq("t"))
        if t is None:
            continue
        txt = t.text or ""
        if not txt.strip():
            p.remove(child)
            continue
        new_txt = pattern.sub("", txt, count=1).lstrip()
        if new_txt:
            t.text = new_txt
            if new_txt[0].isspace() or new_txt[-1].isspace():
                t.set(xmlq("space"), "preserve")
            else:
                t.attrib.pop(xmlq("space"), None)
        else:
            p.remove(child)
        break


def _strip_marker_from_runs(p: etree._Element, pattern: re.Pattern[str]) -> str | None:
    """Find and remove the first marker matching pattern across runs, returning captured label id."""
    _coalesce_adjacent_text_runs(p)
    for child in list(p):
        if not _is_plain_text_run(child):
            continue
        t = child.find(wq("t"))
        if t is None or not t.text:
            continue
        m = pattern.search(t.text)
        if not m:
            continue
        label_id = next(g for g in m.groups() if g is not None).strip()
        cleaned = (t.text[: m.start()] + t.text[m.end() :]).strip()
        if cleaned:
            t.text = cleaned
            t.attrib.pop(xmlq("space"), None)
        else:
            p.remove(child)
        return label_id
    return None


def _build_equation_table(
    omath_para: etree._Element,
    eq_num: int,
    bm_id: int,
    bm_name: str,
    contract: StyleContract,
) -> etree._Element:
    total_dxa = contract.page.content_width_dxa
    right_dxa = cm_to_dxa(contract.equation_num_width_cm)
    left_dxa = total_dxa - right_dxa

    tbl = etree.Element(wq("tbl"))
    tblpr = etree.SubElement(tbl, wq("tblPr"))
    etree.SubElement(tblpr, wq("jc")).set(wq("val"), "center")
    tblw = etree.SubElement(tblpr, wq("tblW"))
    tblw.set(wq("w"), str(total_dxa))
    tblw.set(wq("type"), "dxa")
    etree.SubElement(tblpr, wq("tblLayout")).set(wq("type"), "fixed")

    tbl_bdr = etree.SubElement(tblpr, wq("tblBorders"))
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        etree.SubElement(tbl_bdr, wq(side)).set(wq("val"), "nil")

    tbl_grid = etree.SubElement(tbl, wq("tblGrid"))
    etree.SubElement(tbl_grid, wq("gridCol")).set(wq("w"), str(left_dxa))
    etree.SubElement(tbl_grid, wq("gridCol")).set(wq("w"), str(right_dxa))

    tr = etree.SubElement(tbl, wq("tr"))
    trpr = etree.SubElement(tr, wq("trPr"))
    etree.SubElement(trpr, wq("cantSplit"))

    def _mk_cell(width_dxa: int) -> etree._Element:
        tc = etree.SubElement(tr, wq("tc"))
        tcpr = etree.SubElement(tc, wq("tcPr"))
        tcw = etree.SubElement(tcpr, wq("tcW"))
        tcw.set(wq("w"), str(width_dxa))
        tcw.set(wq("type"), "dxa")
        etree.SubElement(tcpr, wq("vAlign")).set(wq("val"), "center")
        bdrs = etree.SubElement(tcpr, wq("tcBorders"))
        for side in ("top", "left", "bottom", "right"):
            etree.SubElement(bdrs, wq(side)).set(wq("val"), "nil")
        return tc

    tc_left = _mk_cell(left_dxa)
    p_left = etree.SubElement(tc_left, wq("p"))
    ppr_left = etree.SubElement(p_left, wq("pPr"))
    etree.SubElement(ppr_left, wq("jc")).set(wq("val"), "center")
    set_p_spacing(ppr_left, before_pt=4.0, after_pt=4.0, line_multiple=1.0)
    omp_pr = get_or_add(omath_para, mq("oMathParaPr"), insert_first=True)
    get_or_add(omp_pr, mq("jc")).set(mq("val"), "center")
    p_left.append(omath_para)

    tc_right = _mk_cell(right_dxa)
    p_right = etree.SubElement(tc_right, wq("p"))
    ppr_right = etree.SubElement(p_right, wq("pPr"))
    etree.SubElement(ppr_right, wq("jc")).set(wq("val"), "right")
    set_p_spacing(ppr_right, before_pt=4.0, after_pt=4.0, line_multiple=1.0)

    bm_start, bm_end = build_bookmark_pair(bm_id, bm_name)
    p_right.append(bm_start)
    p_right.append(_make_text_run("Eq. ("))
    for run in build_complex_field_runs(r"SEQ Equation \* ARABIC", cached_text=str(eq_num)):
        p_right.append(run)
    p_right.append(_make_text_run(")"))
    p_right.append(bm_end)
    return tbl


def _convert_numbered_equations(
    body: etree._Element,
    contract: StyleContract,
    registry: _BookmarkRegistry,
) -> int:
    eq_count = 0
    idx = 0
    while idx < len(body):
        el = body[idx]
        if el.tag != wq("p"):
            idx += 1
            continue
        m_start = _EQ_START_RE.match(_paragraph_text(el).strip())
        if not m_start:
            idx += 1
            continue

        raw_id = m_start.group(1).strip()
        end_idx = None
        for probe in range(idx + 1, min(idx + 8, len(body))):
            cand = body[probe]
            if cand.tag == wq("p") and _EQ_END_RE.match(_paragraph_text(cand).strip()):
                end_idx = probe
                break
        if end_idx is None:
            idx += 1
            continue

        omath_para: etree._Element | None = None
        for middle_idx in range(idx + 1, end_idx):
            middle = body[middle_idx]
            found_para = middle.find(f".//{mq('oMathPara')}")
            if found_para is not None:
                omath_para = copy.deepcopy(found_para)
                break
            found_inline = middle.find(f".//{mq('oMath')}")
            if found_inline is not None:
                omath_para = etree.Element(mq("oMathPara"))
                omp_pr = etree.SubElement(omath_para, mq("oMathParaPr"))
                etree.SubElement(omp_pr, mq("jc")).set(mq("val"), "center")
                omath_para.append(copy.deepcopy(found_inline))
                break

        if omath_para is None:
            idx += 1
            continue

        eq_count += 1
        bm_id, bm_name = registry.register("eq", raw_id, f"Eq. ({eq_count})")
        eq_tbl = _build_equation_table(omath_para, eq_count, bm_id, bm_name, contract)

        body.insert(idx, eq_tbl)
        to_remove = [body[pos] for pos in range(idx + 1, end_idx + 2) if body[pos].tag == wq("p")]
        for node in to_remove:
            body.remove(node)
        idx += 1
    return eq_count


def _convert_labeled_captions(
    body: etree._Element,
    registry: _BookmarkRegistry,
) -> tuple[int, int]:
    tbl_count = 0
    fig_count = 0

    paragraphs = list(body.findall(wq("p")))
    for p in paragraphs:
        full_text = _paragraph_text(p)
        kind: str | None = None
        raw_id: str | None = None

        if _TBL_MARKER_RE.search(full_text):
            kind = "tbl"
            raw_id = _strip_marker_from_runs(p, _TBL_MARKER_RE)
        elif _FIG_MARKER_RE.search(full_text):
            kind = "fig"
            raw_id = _strip_marker_from_runs(p, _FIG_MARKER_RE)
        else:
            pstyle = _paragraph_style(p)
            if pstyle in ("TableCaption", "ImageCaption"):
                ppr = get_or_add(p, wq("pPr"), insert_first=True)
                if ppr.find(wq("keepNext")) is None:
                    etree.SubElement(ppr, wq("keepNext"))
            continue

        if kind is None or raw_id is None:
            continue

        remaining = _paragraph_text(p).strip()
        if kind == "tbl":
            tbl_count += 1
            seq_num = tbl_count
            seq_instr = r"SEQ Table \* ARABIC"
            style_id = "TableCaption"
            if remaining.startswith("表"):
                _strip_leading_regex_from_runs(p, _ZH_TBL_PREFIX_RE)
                prefix, sep = "表 ", "："
            else:
                _strip_leading_regex_from_runs(p, _EN_TBL_PREFIX_RE)
                prefix, sep = "Table ", ": "
            cached_ref = f"{prefix.strip()} {seq_num}"
        else:
            fig_count += 1
            seq_num = fig_count
            seq_instr = r"SEQ Figure \* ARABIC"
            style_id = "ImageCaption"
            if remaining.startswith("图"):
                _strip_leading_regex_from_runs(p, _ZH_FIG_PREFIX_RE)
                prefix, sep = "图 ", "："
            else:
                _strip_leading_regex_from_runs(p, _EN_FIG_PREFIX_RE)
                prefix, sep = "Figure ", ": "
            cached_ref = f"{prefix.strip()} {seq_num}"

            prev = p.getprevious()
            if prev is not None and prev.tag == wq("p"):
                if _paragraph_style(prev) == "CaptionedFigure" or prev.find(f".//{wq('drawing')}") is not None:
                    prev_ppr = get_or_add(prev, wq("pPr"), insert_first=True)
                    if prev_ppr.find(wq("keepNext")) is None:
                        etree.SubElement(prev_ppr, wq("keepNext"))
                    get_or_add(prev_ppr, wq("jc")).set(wq("val"), "center")

        ppr = _set_paragraph_style(p, style_id)
        if ppr.find(wq("keepNext")) is None:
            etree.SubElement(ppr, wq("keepNext"))

        has_body = bool(_paragraph_text(p).strip()) or p.find(f".//{mq('oMath')}") is not None
        bm_id, bm_name = registry.register(kind, raw_id, cached_ref)
        bm_start, bm_end = build_bookmark_pair(bm_id, bm_name)

        injected: list[etree._Element] = [
            bm_start,
            _make_text_run(prefix),
            *build_complex_field_runs(seq_instr, cached_text=str(seq_num)),
            bm_end,
        ]
        if has_body:
            injected.append(_make_text_run(sep))

        insert_pos = list(p).index(ppr) + 1
        for offset, node in enumerate(injected):
            p.insert(insert_pos + offset, node)

    return tbl_count, fig_count


def _replace_cross_references(doc_root: etree._Element, registry: _BookmarkRegistry) -> int:
    ref_count = 0
    for p in doc_root.findall(f".//{wq('p')}"):
        if "[[MEMO_REF:" not in _paragraph_text(p):
            continue
        _coalesce_adjacent_text_runs(p)

        idx = 0
        while idx < len(p):
            child = p[idx]
            if not _is_plain_text_run(child):
                idx += 1
                continue
            t = child.find(wq("t"))
            if t is None or not t.text or "[[MEMO_REF:" not in t.text:
                idx += 1
                continue

            text = t.text
            rpr = child.find(wq("rPr"))
            replacement: list[etree._Element] = []
            cursor = 0
            for m in _REF_MARKER_RE.finditer(text):
                if m.start() > cursor:
                    replacement.append(_make_text_run(text[cursor : m.start()], rpr))
                kind, raw_id = m.group(1), m.group(2)
                bm_name, cached_label = registry.resolve(kind, raw_id)
                replacement.extend(
                    build_complex_field_runs(f"REF {bm_name} \\h", cached_text=cached_label)
                )
                ref_count += 1
                cursor = m.end()
            if cursor < len(text):
                replacement.append(_make_text_run(text[cursor:], rpr))

            p.remove(child)
            for offset, node in enumerate(replacement):
                p.insert(idx + offset, node)
            idx += len(replacement)

    return ref_count


def _ensure_extra_styles(styles_root: etree._Element, contract: StyleContract) -> None:
    """Ensure TOCHeading (without outlineLvl) and CaptionedFigure exist in word/styles.xml."""
    existing = {st.get(wq("styleId")): st for st in styles_root.findall(wq("style"))}

    if "TOCHeading" not in existing:
        st = etree.SubElement(styles_root, wq("style"))
        st.set(wq("type"), "paragraph")
        st.set(wq("styleId"), "TOCHeading")
        etree.SubElement(st, wq("name")).set(wq("val"), "TOC Heading")
        etree.SubElement(st, wq("basedOn")).set(wq("val"), "Normal")
        etree.SubElement(st, wq("next")).set(wq("val"), "Normal")
        etree.SubElement(st, wq("qFormat"))
        ppr = etree.SubElement(st, wq("pPr"))
        etree.SubElement(ppr, wq("keepNext"))
        etree.SubElement(ppr, wq("keepLines"))
        set_p_spacing(
            ppr,
            before_pt=contract.h1.space_before_pt,
            after_pt=contract.h1.space_after_pt,
            line_multiple=contract.h1.line_spacing,
        )
        rpr = etree.SubElement(st, wq("rPr"))
        set_run_props(
            rpr,
            contract.fonts,
            size_pt=contract.h1.size_pt,
            bold=True,
            color_hex=contract.text_color_hex,
        )

    if "CaptionedFigure" not in existing:
        st = etree.SubElement(styles_root, wq("style"))
        st.set(wq("type"), "paragraph")
        st.set(wq("styleId"), "CaptionedFigure")
        etree.SubElement(st, wq("name")).set(wq("val"), "Captioned Figure")
        etree.SubElement(st, wq("basedOn")).set(wq("val"), "Normal")
        ppr = etree.SubElement(st, wq("pPr"))
        etree.SubElement(ppr, wq("jc")).set(wq("val"), "center")
        etree.SubElement(ppr, wq("keepNext"))
        set_p_spacing(ppr, before_pt=6.0, after_pt=2.0, line_multiple=1.0)


def _insert_toc(body: etree._Element, toc_depth: int) -> int:
    depth = max(1, min(toc_depth, 9))
    insert_idx: int | None = None
    has_cjk_heading = False

    for pos, el in enumerate(body):
        if el.tag == wq("p") and _paragraph_style(el) == "Heading1":
            if _CJK_RE.search(_paragraph_text(el)):
                has_cjk_heading = True
            if insert_idx is None:
                back = pos
                while back > 0 and body[back - 1].tag == wq("bookmarkStart"):
                    back -= 1
                insert_idx = back

    if insert_idx is None:
        insert_idx = 0
        for pos, el in enumerate(body):
            if el.tag == wq("sectPr"):
                insert_idx = pos
                break
            if el.tag == wq("p") and _paragraph_style(el) in _FRONT_MATTER_STYLES:
                insert_idx = pos + 1
            elif el.tag == wq("p"):
                break

    heading_p = etree.Element(wq("p"))
    _set_paragraph_style(heading_p, "TOCHeading")
    heading_p.append(_make_text_run("目录" if has_cjk_heading else "Contents"))

    toc_p = etree.Element(wq("p"))
    _set_paragraph_style(toc_p, "Normal")
    for run in build_complex_field_runs(
        f'TOC \\o "1-{depth}" \\h \\z \\u',
        cached_text="Right-click and select Update Field to populate table of contents.",
        dirty=True,
    ):
        toc_p.append(run)

    body.insert(insert_idx, heading_p)
    body.insert(insert_idx + 1, toc_p)
    return 1


def _strip_redundant_direct_formatting(body: etree._Element) -> None:
    """Strip font/size/color/shading overrides from non-table runs so styles govern appearance."""
    for el in body:
        if el.tag != wq("p"):
            continue
        for run in el.findall(wq("r")):
            rpr = run.find(wq("rPr"))
            if rpr is None:
                continue
            for child in list(rpr):
                if child.tag in _REDUNDANT_RPR_TAGS:
                    rpr.remove(child)
            if len(rpr) == 0:
                run.remove(rpr)


def _update_running_headers(
    staging: Path,
    doc_root: etree._Element,
    header_title: str,
    contract: StyleContract,
) -> None:
    rels_file = staging / "word" / "_rels" / "document.xml.rels"
    target_paths: list[Path] = []
    if rels_file.is_file():
        rels_root = parse_xml_bytes(rels_file.read_bytes())
        rel_map = {
            rel.get("Id"): rel.get("Target")
            for rel in rels_root.findall(f"{{{PKG_REL_NS}}}Relationship")
            if rel.get("Id") and rel.get("Target")
        }
        for href in doc_root.findall(f".//{wq('headerReference')}"):
            if href.get(wq("type")) == "default":
                rid = href.get(rq("id"))
                rel_target = rel_map.get(rid or "")
                if rel_target:
                    candidate = (staging / "word" / rel_target).resolve()
                    if candidate.is_file() and candidate not in target_paths:
                        target_paths.append(candidate)

    if not target_paths:
        target_paths = sorted((staging / "word").glob("header*.xml"))

    for hpath in target_paths:
        hroot = parse_xml_bytes(hpath.read_bytes())
        paragraphs = hroot.findall(f".//{wq('p')}")
        if not paragraphs:
            continue
        p = paragraphs[0]
        ppr = p.find(wq("pPr"))
        for child in list(p):
            if child is not ppr:
                p.remove(child)
        r = etree.SubElement(p, wq("r"))
        rpr = etree.SubElement(r, wq("rPr"))
        set_run_props(
            rpr,
            contract.fonts,
            size_pt=contract.header_size_pt,
            color_hex=contract.text_color_hex,
        )
        t = etree.SubElement(r, wq("t"))
        if header_title and (header_title[0].isspace() or header_title[-1].isspace()):
            t.set(xmlq("space"), "preserve")
        t.text = header_title
        hpath.write_bytes(serialize_xml(hroot))


def postprocess_compiled_docx(
    docx_path: Path,
    contract: StyleContract,
    *,
    header_title: str | None = None,
    include_toc: bool = False,
    toc_depth: int = 3,
) -> dict[str, int]:
    """Post-process a Pandoc-compiled .docx into academic Booktabs, fields, styles, and OMML."""
    if not docx_path.is_file():
        raise FileNotFoundError(f"Compiled docx not found: {docx_path}")

    counts: dict[str, int] = {
        "equations": 0,
        "tables": 0,
        "figures": 0,
        "cross_refs": 0,
        "toc_inserted": 0,
    }

    with unpacked_docx(docx_path) as staging:
        styles_file = staging / "word" / "styles.xml"
        if styles_file.is_file():
            styles_root = parse_xml_bytes(styles_file.read_bytes())
            ensure_style_definitions(styles_root, contract)
            _ensure_extra_styles(styles_root, contract)
            if contract.monochrome:
                sweep_monochrome_part(styles_root, contract.text_color_hex)
            styles_file.write_bytes(serialize_xml(styles_root))

        settings_file = staging / "word" / "settings.xml"
        if settings_file.is_file():
            settings_root = parse_xml_bytes(settings_file.read_bytes())
            ensure_settings_update_fields(settings_root)
            settings_file.write_bytes(serialize_xml(settings_root))

        doc_file = staging / "word" / "document.xml"
        doc_root = parse_xml_bytes(doc_file.read_bytes())
        body = doc_root.find(wq("body"))
        if body is None:
            raise ValueError(f"Malformed docx without <w:body>: {docx_path}")

        registry = _BookmarkRegistry(doc_root)
        counts["equations"] = _convert_numbered_equations(body, contract, registry)
        labeled_tables, labeled_figures = _convert_labeled_captions(body, registry)
        counts["cross_refs"] = _replace_cross_references(doc_root, registry)

        if include_toc:
            counts["toc_inserted"] = _insert_toc(body, toc_depth)

        _strip_redundant_direct_formatting(body)

        data_tables = 0
        for tbl in body.findall(f".//{wq('tbl')}"):
            if is_equation_layout_table(tbl):
                continue
            apply_booktabs_to_table(tbl, contract)
            data_tables += 1

        drawing_count = len(body.findall(f".//{wq('drawing')}"))
        counts["tables"] = max(data_tables, labeled_tables)
        counts["figures"] = max(labeled_figures, drawing_count)

        for omath in doc_root.findall(f".//{mq('oMath')}"):
            normalize_omath_element(
                omath,
                contract.fonts,
                color_hex=contract.text_color_hex,
                size_pt=contract.body_size_pt,
            )
        normalize_display_math_spacing(doc_root)

        for sect_pr in doc_root.findall(f".//{wq('sectPr')}"):
            apply_page_geometry(sect_pr, contract)

        if header_title is not None:
            _update_running_headers(staging, doc_root, header_title, contract)

        if contract.monochrome:
            sweep_monochrome_part(doc_root, contract.text_color_hex)
            for pattern in ("header*.xml", "footer*.xml", "footnotes.xml", "endnotes.xml"):
                for part in sorted((staging / "word").glob(pattern)):
                    part_root = parse_xml_bytes(part.read_bytes())
                    sweep_monochrome_part(part_root, contract.text_color_hex)
                    part.write_bytes(serialize_xml(part_root))

        doc_file.write_bytes(serialize_xml(doc_root))
        pack_docx_atomic(staging, docx_path)

    return counts
