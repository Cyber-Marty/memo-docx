from __future__ import annotations

import copy
import re
from pathlib import Path

from lxml import etree

from memo_docx.models import StyleContract, cm_to_dxa
from memo_docx.ooxml import (
    PKG_REL_NS,
    R_NS,
    W_NS,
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
    set_p_border,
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

_EXPLICIT_TBL_CAPTION_RE = re.compile(
    r"^(?:表\s*\d+\s*[:：.．]?|表\s*[:：]|Table\s+\d+\b)",
    flags=re.IGNORECASE,
)
_EXPLICIT_FIG_CAPTION_RE = re.compile(
    r"^(?:图\s*\d+\s*[:：.．]?|图\s*[:：]|(?:Figure|Fig\.)\s+\d+\b)",
    flags=re.IGNORECASE,
)

_CJK_RE = re.compile(r"[\u4e00-\u9fff]")

_HEADER_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
_HEADER_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"
_CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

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
        "AbstractTitle",
        "Abstract",
    }
)


class _BookmarkRegistry:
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
        clean_id = raw_id.strip()
        key = (kind, clean_id)
        if key in self._entries:
            raise ValueError(f"Duplicate {kind} label: {raw_id!r}")
        base = self.sanitize_name(kind, clean_id)
        name = base
        suffix = 2
        while name in self._used_names:
            tail = f"_{suffix}"
            name = f"{base[: 40 - len(tail)]}{tail}"
            suffix += 1
        self._used_names.add(name)
        bm_id = self._next_id
        self._next_id += 1
        self._entries[key] = (name, cached_label)
        return bm_id, name

    def resolve(self, kind: str, raw_id: str) -> tuple[str, str]:
        key = (kind, raw_id.strip())
        if key in self._entries:
            return self._entries[key]
        raise ValueError(f"Unresolved cross-reference @{kind}:{raw_id}")


def _paragraph_text(p: etree._Element) -> str:
    return "".join(t.text or "" for t in p.findall(f".//{wq('t')}"))


def _has_cjk_headings_or_title(body: etree._Element) -> bool:
    for el in body:
        if el.tag != wq("p"):
            continue
        pstyle = _paragraph_style(el) or ""
        if pstyle == "Title" or re.fullmatch(r"Heading([1-9])", pstyle):
            if _CJK_RE.search(_paragraph_text(el)):
                return True
    return False


def _normalize_front_matter_abstract(body: etree._Element, *, is_cjk: bool) -> None:
    seen_first_abstract = False
    for el in list(body):
        if el.tag != wq("p") or _paragraph_style(el) != "Abstract":
            continue
        prev = el.getprevious()
        if prev is not None and prev.tag == wq("p"):
            prev_style = _paragraph_style(prev)
            prev_txt = _paragraph_text(prev).strip().rstrip(":：").strip().lower()
            if prev_style == "AbstractTitle" or prev_txt in ("abstract", "摘要"):
                body.remove(prev)
        if not seen_first_abstract:
            seen_first_abstract = True
            abs_txt = _paragraph_text(el).lstrip()
            has_lead = bool(re.match(r"^(?:摘要|Abstract)\b\s*[:：.]?|^摘要\s*[:：]", abs_txt, flags=re.IGNORECASE))
            if not has_lead:
                lead_rpr = etree.Element(wq("rPr"))
                etree.SubElement(lead_rpr, wq("b"))
                lead_run = _make_text_run("摘要：" if is_cjk else "Abstract: ", lead_rpr)
                ppr = el.find(wq("pPr"))
                ins_idx = (list(el).index(ppr) + 1) if ppr is not None else 0
                el.insert(ins_idx, lead_run)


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
    _coalesce_adjacent_text_runs(p)
    lead_runs: list[tuple[etree._Element, etree._Element, str]] = []
    for child in list(p):
        if child.tag == wq("pPr"):
            continue
        if not _is_plain_text_run(child):
            break
        t = child.find(wq("t"))
        if t is None:
            continue
        lead_runs.append((child, t, t.text or ""))

    if not lead_runs:
        return

    combined = "".join(txt for _, _, txt in lead_runs)
    lead_ws = len(combined) - len(combined.lstrip())
    m = pattern.match(combined[lead_ws:])
    if not m:
        return

    cut = lead_ws + m.end()
    while cut < len(combined) and combined[cut].isspace():
        cut += 1

    remaining_cut = cut
    for child, t, txt in lead_runs:
        if remaining_cut <= 0:
            break
        if len(txt) <= remaining_cut:
            remaining_cut -= len(txt)
            p.remove(child)
        else:
            new_txt = txt[remaining_cut:]
            remaining_cut = 0
            t.text = new_txt
            if new_txt[0].isspace() or new_txt[-1].isspace():
                t.set(xmlq("space"), "preserve")
            else:
                t.attrib.pop(xmlq("space"), None)


def _strip_marker_from_runs(p: etree._Element, pattern: re.Pattern[str]) -> str | None:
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


def _cell_usable_width_dxa(tc: etree._Element, contract: StyleContract) -> int:
    tr = tc.getparent()
    tbl = tr.getparent() if tr is not None else None
    cell_dxa: int | None = None

    if tr is not None and tr.tag == wq("tr") and tbl is not None and tbl.tag == wq("tbl"):
        col_cursor = 0
        span = 1
        for cand in tr.findall(wq("tc")):
            tcpr = cand.find(wq("tcPr"))
            span_el = tcpr.find(wq("gridSpan")) if tcpr is not None else None
            cand_span = int(span_el.get(wq("val")) or 1) if span_el is not None else 1
            if cand is tc:
                span = cand_span
                break
            col_cursor += cand_span

        tbl_grid = tbl.find(wq("tblGrid"))
        if tbl_grid is not None:
            gcs = [int(gc.get(wq("w")) or 0) for gc in tbl_grid.findall(wq("gridCol"))]
            grid_sum = sum(gcs)
            if grid_sum > 0 and col_cursor + span <= len(gcs):
                raw_col_w = sum(gcs[col_cursor : col_cursor + span])
                if tbl.getparent() is not None and tbl.getparent().tag == wq("body"):
                    cell_dxa = int(round(contract.page.content_width_dxa * (raw_col_w / grid_sum)))
                else:
                    cell_dxa = raw_col_w

    if cell_dxa is None:
        tcpr = tc.find(wq("tcPr"))
        tcw = tcpr.find(wq("tcW")) if tcpr is not None else None
        if tcw is not None and tcw.get(wq("type")) == "dxa":
            try:
                val = int(tcw.get(wq("w")) or 0)
                if val > 0:
                    cell_dxa = val
            except ValueError:
                pass

    if cell_dxa is None:
        cell_dxa = max(contract.page.content_width_dxa // 2, cm_to_dxa(4.0))

    usable = cell_dxa - 2 * contract.booktabs.cell_pad_lr_dxa
    return max(usable, cm_to_dxa(3.0))


def _build_equation_table(
    omath_para: etree._Element,
    eq_num: int,
    bm_id: int,
    bm_name: str,
    contract: StyleContract,
    *,
    total_width_dxa: int | None = None,
    eq_prefix: str = "Eq. (",
) -> etree._Element:
    total_dxa = total_width_dxa if total_width_dxa is not None else contract.page.content_width_dxa
    target_right = cm_to_dxa(contract.equation_num_width_cm)
    right_dxa = min(target_right, max(total_dxa // 3, 600))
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
    p_right.append(_make_text_run(eq_prefix))
    for run in build_complex_field_runs(r"SEQ Equation \* ARABIC", cached_text=str(eq_num)):
        p_right.append(run)
    p_right.append(_make_text_run(")"))
    p_right.append(bm_end)
    return tbl


def _extract_omath_para(container: etree._Element, start_idx: int, end_idx: int) -> etree._Element | None:
    for middle_idx in range(start_idx, end_idx):
        middle = container[middle_idx]
        found_para = middle.find(f".//{mq('oMathPara')}")
        if found_para is not None:
            return copy.deepcopy(found_para)
        found_inline = middle.find(f".//{mq('oMath')}")
        if found_inline is not None:
            omath_para = etree.Element(mq("oMathPara"))
            omp_pr = etree.SubElement(omath_para, mq("oMathParaPr"))
            etree.SubElement(omp_pr, mq("jc")).set(mq("val"), "center")
            omath_para.append(copy.deepcopy(found_inline))
            return omath_para
    return None


def _convert_numbered_equations(
    body: etree._Element,
    contract: StyleContract,
    registry: _BookmarkRegistry,
    *,
    is_cjk: bool = False,
) -> int:
    containers: list[etree._Element] = []
    seen_ids: set[int] = set()
    for p in body.findall(f".//{wq('p')}"):
        parent = p.getparent()
        if parent is not None and id(parent) not in seen_ids:
            seen_ids.add(id(parent))
            containers.append(parent)

    eq_count = 0
    for container in containers:
        idx = 0
        in_cell = container.tag == wq("tc")
        while idx < len(container):
            el = container[idx]
            if el.tag != wq("p"):
                idx += 1
                continue
            m_start = _EQ_START_RE.match(_paragraph_text(el).strip())
            if not m_start:
                idx += 1
                continue

            raw_id = m_start.group(1).strip()
            end_idx = None
            for probe in range(idx + 1, min(idx + 8, len(container))):
                cand = container[probe]
                if cand.tag == wq("p") and _EQ_END_RE.match(_paragraph_text(cand).strip()):
                    end_idx = probe
                    break
            if end_idx is None:
                idx += 1
                continue

            omath_para = _extract_omath_para(container, idx + 1, end_idx)
            if omath_para is None:
                idx += 1
                continue

            eq_count += 1
            eq_prefix = "式 (" if is_cjk else "Eq. ("
            bm_id, bm_name = registry.register("eq", raw_id, f"{eq_prefix}{eq_count})")
            total_w = _cell_usable_width_dxa(container, contract) if in_cell else None
            eq_tbl = _build_equation_table(
                omath_para,
                eq_count,
                bm_id,
                bm_name,
                contract,
                total_width_dxa=total_w,
                eq_prefix=eq_prefix,
            )

            container.insert(idx, eq_tbl)
            to_remove = [container[pos] for pos in range(idx + 1, end_idx + 2) if container[pos].tag == wq("p")]
            for node in to_remove:
                container.remove(node)
            if in_cell and (len(container) == 0 or container[-1].tag != wq("p")):
                # WordprocessingML requires every w:tc to end with a w:p block element.
                tail_p = etree.SubElement(container, wq("p"))
                tail_ppr = etree.SubElement(tail_p, wq("pPr"))
                set_p_spacing(tail_ppr, before_pt=0.0, after_pt=0.0, line_multiple=1.0)
            idx += 1
    return eq_count


def _infer_unlabeled_caption_kind(p: etree._Element) -> str | None:
    pstyle = _paragraph_style(p)
    if pstyle == "TableCaption":
        return "tbl"
    if pstyle == "ImageCaption":
        return "fig"
    if pstyle != "Caption":
        return None

    for sibling in (p.getprevious(), p.getnext()):
        if sibling is None:
            continue
        if sibling.tag == wq("tbl") and not is_equation_layout_table(sibling):
            return "tbl"
        if sibling.tag == wq("p"):
            sstyle = _paragraph_style(sibling)
            if (
                sstyle == "CaptionedFigure"
                or sibling.find(f".//{wq('drawing')}") is not None
                or sibling.find(f".//{wq('pict')}") is not None
            ):
                return "fig"
            if sstyle == "TableNote":
                return "tbl"

    txt = _paragraph_text(p).strip()
    if _EXPLICIT_TBL_CAPTION_RE.match(txt):
        return "tbl"
    if _EXPLICIT_FIG_CAPTION_RE.match(txt):
        return "fig"
    return None


def _convert_labeled_captions(
    body: etree._Element,
    registry: _BookmarkRegistry,
    *,
    is_cjk: bool = False,
) -> tuple[int, int]:
    tbl_count = 0
    fig_count = 0

    paragraphs = list(body.findall(f".//{wq('p')}"))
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
            kind = _infer_unlabeled_caption_kind(p)
            if kind is None:
                continue

        has_existing_seq = any(
            "SEQ " in (it.text or "") for it in p.findall(f".//{wq('instrText')}")
        )
        if has_existing_seq:
            if kind == "tbl":
                tbl_count += 1
            else:
                fig_count += 1
            ppr = get_or_add(p, wq("pPr"), insert_first=True)
            if ppr.find(wq("keepNext")) is None:
                etree.SubElement(ppr, wq("keepNext"))
            continue

        remaining = _paragraph_text(p).strip()
        if kind == "tbl":
            tbl_count += 1
            seq_num = tbl_count
            seq_instr = r"SEQ Table \* ARABIC"
            style_id = "TableCaption"
            use_zh_tbl = remaining.startswith("表") or (
                is_cjk and not bool(re.match(r"^Table\b", remaining, flags=re.IGNORECASE))
            )
            if use_zh_tbl:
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
            use_zh_fig = remaining.startswith("图") or (
                is_cjk and not bool(re.match(r"^(?:Figure|Fig\.)\b", remaining, flags=re.IGNORECASE))
            )
            if use_zh_fig:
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
        if raw_id is not None:
            bm_id, bm_name = registry.register(kind, raw_id, cached_ref)
            bm_start, bm_end = build_bookmark_pair(bm_id, bm_name)
            injected: list[etree._Element] = [
                bm_start,
                _make_text_run(prefix),
                *build_complex_field_runs(seq_instr, cached_text=str(seq_num)),
                bm_end,
            ]
        else:
            injected = [
                _make_text_run(prefix),
                *build_complex_field_runs(seq_instr, cached_text=str(seq_num)),
            ]
        if has_body:
            injected.append(_make_text_run(sep))

        insert_pos = list(p).index(ppr) + 1
        for offset, node in enumerate(injected):
            p.insert(insert_pos + offset, node)

    return tbl_count, fig_count


_REDUNDANT_EN_TBL_RE = re.compile(r"(?:^|(?<=[\s(\[（【]))(?:Table|Tbl\.)[ \t\u00a0]*$", re.IGNORECASE)
_REDUNDANT_EN_FIG_RE = re.compile(r"(?:^|(?<=[\s(\[（【]))(?:Figure|Fig\.)[ \t\u00a0]*$", re.IGNORECASE)
_REDUNDANT_EN_EQ_RE = re.compile(r"(?:^|(?<=[\s(\[（【]))(?:Equation|Eq\.)[ \t\u00a0]*$", re.IGNORECASE)
_REDUNDANT_ZH_TBL_RE = re.compile(r"表[ \t\u00a0]*$")
_REDUNDANT_ZH_FIG_RE = re.compile(r"图[ \t\u00a0]*$")
_REDUNDANT_ZH_EQ_RE = re.compile(r"(?:公式|式)[ \t\u00a0]*$")


def _strip_redundant_ref_prefix(chunk: str, cached_label: str) -> str:
    if not chunk:
        return chunk
    if cached_label.startswith("Table"):
        return _REDUNDANT_EN_TBL_RE.sub("", chunk)
    if cached_label.startswith("表"):
        return _REDUNDANT_ZH_TBL_RE.sub("", chunk)
    if cached_label.startswith("Figure"):
        return _REDUNDANT_EN_FIG_RE.sub("", chunk)
    if cached_label.startswith("图"):
        return _REDUNDANT_ZH_FIG_RE.sub("", chunk)
    if cached_label.startswith("Eq."):
        return _REDUNDANT_EN_EQ_RE.sub("", chunk)
    if cached_label.startswith("式"):
        return _REDUNDANT_ZH_EQ_RE.sub("", chunk)
    return chunk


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
                kind, raw_id = m.group(1), m.group(2)
                bm_name, cached_label = registry.resolve(kind, raw_id)
                if m.start() > cursor:
                    prefix_chunk = _strip_redundant_ref_prefix(text[cursor : m.start()], cached_label)
                    if prefix_chunk:
                        replacement.append(_make_text_run(prefix_chunk, rpr))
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


def _insert_toc(body: etree._Element, toc_depth: int) -> int:
    depth = max(1, min(toc_depth, 9))
    has_cjk_heading = False
    heading_entries: list[tuple[int, str]] = []

    for el in body:
        if el.tag != wq("p"):
            continue
        pstyle = _paragraph_style(el) or ""
        m_lvl = re.fullmatch(r"Heading([1-9])", pstyle)
        if m_lvl:
            lvl = int(m_lvl.group(1))
            htxt = _paragraph_text(el).strip()
            if _CJK_RE.search(htxt):
                has_cjk_heading = True
            if lvl <= depth and htxt:
                heading_entries.append((lvl, htxt))

    insert_idx = 0
    front_bm_ids: set[str] = set()
    for pos, el in enumerate(body):
        if el.tag == wq("sectPr"):
            insert_idx = pos
            break
        if el.tag == wq("bookmarkStart"):
            bm_id = el.get(wq("id"))
            if bm_id is not None:
                front_bm_ids.add(bm_id)
            continue
        if el.tag == wq("bookmarkEnd"):
            bm_id = el.get(wq("id"))
            if bm_id in front_bm_ids:
                insert_idx = pos + 1
                continue
            break
        if el.tag == wq("p") and _paragraph_style(el) in _FRONT_MATTER_STYLES:
            insert_idx = pos + 1
            continue
        break

    heading_p = etree.Element(wq("p"))
    _set_paragraph_style(heading_p, "TOCHeading")
    heading_p.append(_make_text_run("目录" if has_cjk_heading else "Contents"))

    toc_instr = f'TOC \\o "1-{depth}" \\h \\z \\u'
    toc_paras: list[etree._Element] = []

    if heading_entries:
        for idx_h, (lvl, title_txt) in enumerate(heading_entries):
            tp = etree.Element(wq("p"))
            _set_paragraph_style(tp, f"TOC{min(lvl, 3)}")
            if idx_h == 0:
                r_begin = etree.Element(wq("r"))
                fc_begin = etree.SubElement(r_begin, wq("fldChar"))
                fc_begin.set(wq("fldCharType"), "begin")
                fc_begin.set(wq("dirty"), "true")
                r_instr = etree.Element(wq("r"))
                it = etree.SubElement(r_instr, wq("instrText"))
                it.set(xmlq("space"), "preserve")
                it.text = f" {toc_instr} "
                r_sep = etree.Element(wq("r"))
                etree.SubElement(r_sep, wq("fldChar")).set(wq("fldCharType"), "separate")
                tp.extend([r_begin, r_instr, r_sep])
            tp.append(_make_text_run(title_txt))
            if idx_h == len(heading_entries) - 1:
                r_end = etree.Element(wq("r"))
                etree.SubElement(r_end, wq("fldChar")).set(wq("fldCharType"), "end")
                tp.append(r_end)
            toc_paras.append(tp)
    else:
        fallback = "右键更新域以刷新目录。" if has_cjk_heading else "Update field in Word to populate contents."
        toc_p = etree.Element(wq("p"))
        _set_paragraph_style(toc_p, "Normal")
        for run in build_complex_field_runs(toc_instr, cached_text=fallback, dirty=True):
            toc_p.append(run)
        toc_paras.append(toc_p)

    body.insert(insert_idx, heading_p)
    for offset, tp in enumerate(toc_paras, start=1):
        body.insert(insert_idx + offset, tp)
    return 1


def _strip_redundant_direct_formatting(body: etree._Element) -> None:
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


def _resolve_word_rel_target(staging: Path, target: str) -> Path | None:
    clean = target.split("#", 1)[0].strip()
    if not clean:
        return None
    staging_root = staging.resolve()
    if clean.startswith("/"):
        resolved = (staging_root / clean.lstrip("/")).resolve()
    else:
        resolved = (staging_root / "word" / clean).resolve()
    if not resolved.is_relative_to(staging_root):
        return None
    return resolved


def _next_header_part_name(staging: Path) -> str:
    idx = 1
    while (staging / "word" / f"header{idx}.xml").exists():
        idx += 1
    return f"header{idx}.xml"


def _next_rel_id(rels_root: etree._Element) -> str:
    existing = {
        rel.get("Id")
        for rel in rels_root.findall(f"{{{PKG_REL_NS}}}Relationship")
        if rel.get("Id")
    }
    idx = 1
    while f"rId{idx}" in existing:
        idx += 1
    return f"rId{idx}"


def _ensure_header_content_type(staging: Path, part_name: str) -> None:
    ct_file = staging / "[Content_Types].xml"
    if not ct_file.is_file():
        return
    ct_root = parse_xml_bytes(ct_file.read_bytes())
    override_tag = f"{{{_CONTENT_TYPES_NS}}}Override"
    expected_part = f"/word/{part_name.lstrip('/')}"
    for ov in ct_root.findall(override_tag):
        if ov.get("PartName") == expected_part:
            return
    ov = etree.SubElement(ct_root, override_tag)
    ov.set("PartName", expected_part)
    ov.set("ContentType", _HEADER_CONTENT_TYPE)
    ct_file.write_bytes(serialize_xml(ct_root))


def _make_header_text_run(text: str, contract: StyleContract) -> etree._Element:
    r = etree.Element(wq("r"))
    rpr = etree.SubElement(r, wq("rPr"))
    set_run_props(
        rpr,
        contract.fonts,
        size_pt=contract.header_size_pt,
        color_hex=contract.text_color_hex,
    )
    t = etree.SubElement(r, wq("t"))
    if text and (text[0].isspace() or text[-1].isspace()):
        t.set(xmlq("space"), "preserve")
    t.text = text
    return r


def _create_default_header_xml(header_title: str, contract: StyleContract) -> etree._Element:
    hdr = etree.Element(wq("hdr"), nsmap={"w": W_NS, "r": R_NS})
    p = etree.SubElement(hdr, wq("p"))
    ppr = etree.SubElement(p, wq("pPr"))
    etree.SubElement(ppr, wq("pStyle")).set(wq("val"), "Header")
    etree.SubElement(ppr, wq("jc")).set(wq("val"), "right")
    set_p_spacing(ppr, before_pt=0.0, after_pt=2.0, line_multiple=1.0)
    set_p_border(ppr, "bottom", 4, contract.text_color_hex, space_pt=3)
    p.append(_make_header_text_run(header_title, contract))
    return hdr


def _is_field_node(node: etree._Element | None) -> bool:
    if node is None:
        return False
    if node.tag == wq("fldSimple"):
        return True
    if node.tag == wq("r"):
        return node.find(wq("fldChar")) is not None or node.find(wq("instrText")) is not None
    return False


def _header_has_nonfield_text(hroot: etree._Element) -> bool:
    for p in hroot.findall(f".//{wq('p')}"):
        fld_depth = 0
        for child in p:
            if child.tag == wq("fldSimple"):
                continue
            if child.tag != wq("r"):
                continue
            fcs = child.findall(wq("fldChar"))
            has_instr = child.find(wq("instrText")) is not None
            was_in_field = fld_depth > 0
            for fc in fcs:
                ftype = fc.get(wq("fldCharType"))
                if ftype == "begin":
                    fld_depth += 1
                elif ftype == "end":
                    fld_depth = max(0, fld_depth - 1)
            if was_in_field or fld_depth > 0 or fcs or has_instr:
                continue
            if any((t.text or "").strip() for t in child.findall(wq("t"))):
                return True
    return False


def _rewrite_header_paragraph(
    p: etree._Element,
    header_title: str,
    contract: StyleContract,
    *,
    insert_title: bool,
) -> bool:
    ppr = p.find(wq("pPr"))
    fld_depth = 0
    kept: list[etree._Element] = []
    insert_pos: int | None = None
    changed = False

    for child in list(p):
        if child is ppr:
            kept.append(child)
            continue
        if child.tag == wq("fldSimple"):
            kept.append(child)
            continue
        if child.tag == wq("r"):
            fcs = child.findall(wq("fldChar"))
            has_instr = child.find(wq("instrText")) is not None
            was_in_field = fld_depth > 0
            for fc in fcs:
                ftype = fc.get(wq("fldCharType"))
                if ftype == "begin":
                    fld_depth += 1
                elif ftype == "end":
                    fld_depth = max(0, fld_depth - 1)
            if was_in_field or fld_depth > 0 or fcs or has_instr:
                kept.append(child)
                continue

            has_tab_only = (
                (child.find(wq("tab")) is not None or child.find(wq("ptab")) is not None)
                and not "".join(t.text or "" for t in child.findall(wq("t")))
            )
            if has_tab_only:
                kept.append(child)
                continue

            if insert_pos is None:
                insert_pos = len(kept)
            changed = True
            continue

        kept.append(child)

    if not insert_title and not changed:
        return False

    for child in list(p):
        p.remove(child)
    for node in kept:
        p.append(node)

    if insert_title:
        if insert_pos is None:
            insert_pos = 1 if (ppr is not None and len(p) > 0 and p[0] is ppr) else 0
        nodes_to_insert: list[etree._Element] = []
        prev_node = p[insert_pos - 1] if insert_pos > 0 else None
        next_node = p[insert_pos] if insert_pos < len(p) else None

        if header_title and _is_field_node(prev_node):
            nodes_to_insert.append(_make_header_text_run(" | ", contract))
        nodes_to_insert.append(_make_header_text_run(header_title, contract))
        if header_title and _is_field_node(next_node):
            nodes_to_insert.append(_make_header_text_run(" | ", contract))

        for offset, node in enumerate(nodes_to_insert):
            p.insert(insert_pos + offset, node)
        changed = True

    return changed


def _rewrite_header_part(
    hpath: Path,
    header_title: str,
    contract: StyleContract,
    *,
    clear_only: bool = False,
) -> None:
    hroot = parse_xml_bytes(hpath.read_bytes())
    paragraphs = hroot.findall(f".//{wq('p')}")
    if not paragraphs:
        return
    modified = _rewrite_header_paragraph(
        paragraphs[0],
        header_title,
        contract,
        insert_title=not clear_only,
    )
    for extra_p in paragraphs[1:]:
        if _rewrite_header_paragraph(extra_p, header_title, contract, insert_title=False):
            modified = True
    if modified:
        hpath.write_bytes(serialize_xml(hroot))


def _update_running_headers(
    staging: Path,
    doc_root: etree._Element,
    header_title: str,
    contract: StyleContract,
) -> None:
    rels_file = staging / "word" / "_rels" / "document.xml.rels"
    if rels_file.is_file():
        rels_root = parse_xml_bytes(rels_file.read_bytes())
    else:
        rels_file.parent.mkdir(parents=True, exist_ok=True)
        rels_root = etree.Element(f"{{{PKG_REL_NS}}}Relationships")

    rel_map = {
        rel.get("Id"): rel.get("Target")
        for rel in rels_root.findall(f"{{{PKG_REL_NS}}}Relationship")
        if rel.get("Id")
        and rel.get("Target")
        and (rel.get("TargetMode") or "").lower() != "external"
    }

    update_paths: list[Path] = []
    first_paths: list[Path] = []
    sect_prs = doc_root.findall(f".//{wq('sectPr')}")

    synth_rid: str | None = None
    rels_modified = False

    def _ensure_synthesized_default_header() -> str:
        nonlocal synth_rid, rels_modified
        if synth_rid is not None:
            return synth_rid
        part_name = _next_header_part_name(staging)
        header_file = staging / "word" / part_name
        header_file.write_bytes(serialize_xml(_create_default_header_xml(header_title, contract)))
        _ensure_header_content_type(staging, part_name)
        synth_rid = _next_rel_id(rels_root)
        rel_el = etree.SubElement(rels_root, f"{{{PKG_REL_NS}}}Relationship")
        rel_el.set("Id", synth_rid)
        rel_el.set("Type", _HEADER_REL_TYPE)
        rel_el.set("Target", part_name)
        rel_map[synth_rid] = part_name
        rels_modified = True
        return synth_rid

    for sect_pr in sect_prs:
        has_valid_default = False
        for href in sect_pr.findall(wq("headerReference")):
            htype = href.get(wq("type")) or "default"
            rid = href.get(rq("id")) or ""
            rel_target = rel_map.get(rid)
            if not rel_target:
                continue
            candidate = _resolve_word_rel_target(staging, rel_target)
            if candidate is None or not candidate.is_file():
                continue
            if htype == "default":
                has_valid_default = True
                if candidate not in update_paths:
                    update_paths.append(candidate)
            elif htype == "even":
                if candidate not in update_paths:
                    update_paths.append(candidate)
            elif htype == "first":
                if candidate not in first_paths:
                    first_paths.append(candidate)

        if not has_valid_default:
            rid = _ensure_synthesized_default_header()
            href_el = etree.Element(wq("headerReference"))
            href_el.set(wq("type"), "default")
            href_el.set(rq("id"), rid)
            sect_pr.insert(0, href_el)

    if not sect_prs:
        update_paths = sorted((staging / "word").glob("header*.xml"))

    if rels_modified:
        rels_file.write_bytes(serialize_xml(rels_root))

    for hpath in update_paths:
        _rewrite_header_part(hpath, header_title, contract, clear_only=False)

    update_set = set(update_paths)
    for fpath in first_paths:
        if fpath in update_set:
            continue
        if not contract.page.different_first_page:
            _rewrite_header_part(fpath, header_title, contract, clear_only=False)
        else:
            hroot = parse_xml_bytes(fpath.read_bytes())
            if _header_has_nonfield_text(hroot):
                _rewrite_header_part(fpath, header_title, contract, clear_only=True)


def postprocess_compiled_docx(
    docx_path: Path,
    contract: StyleContract,
    *,
    header_title: str | None = None,
    include_toc: bool = False,
    toc_depth: int = 3,
) -> dict[str, int]:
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

        for sect_pr in doc_root.findall(f".//{wq('sectPr')}"):
            apply_page_geometry(sect_pr, contract)

        is_cjk = _has_cjk_headings_or_title(body)
        if is_cjk and styles_file.is_file():
            cjk_styles_root = parse_xml_bytes(styles_file.read_bytes())
            for st in cjk_styles_root.findall(wq("style")):
                if st.get(wq("styleId")) == "Subtitle":
                    st_rpr = st.find(wq("rPr"))
                    if st_rpr is not None:
                        for it_tag in (wq("i"), wq("iCs")):
                            it_el = st_rpr.find(it_tag)
                            if it_el is not None:
                                st_rpr.remove(it_el)
                    break
            styles_file.write_bytes(serialize_xml(cjk_styles_root))
        _normalize_front_matter_abstract(body, is_cjk=is_cjk)

        registry = _BookmarkRegistry(doc_root)
        counts["equations"] = _convert_numbered_equations(body, contract, registry, is_cjk=is_cjk)
        labeled_tables, labeled_figures = _convert_labeled_captions(body, registry, is_cjk=is_cjk)
        counts["cross_refs"] = _replace_cross_references(doc_root, registry)
        for notes_part_name in ("footnotes.xml", "endnotes.xml"):
            notes_file = staging / "word" / notes_part_name
            if notes_file.is_file():
                notes_root = parse_xml_bytes(notes_file.read_bytes())
                replaced_notes = _replace_cross_references(notes_root, registry)
                if replaced_notes:
                    counts["cross_refs"] += replaced_notes
                    notes_file.write_bytes(serialize_xml(notes_root))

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
