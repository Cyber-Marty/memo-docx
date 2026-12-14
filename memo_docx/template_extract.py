from __future__ import annotations

import posixpath
import re
import urllib.parse
from pathlib import Path

from lxml import etree

from memo_docx.models import (
    DXA_PER_CM,
    DXA_PER_PT,
    BooktabsSpec,
    FontStack,
    HeadingSpec,
    PageGeometry,
    StyleContract,
)
from memo_docx.ooxml import (
    PKG_REL_NS,
    R_NS,
    is_equation_layout_table,
    mq,
    pack_docx_atomic,
    parse_xml_bytes,
    serialize_xml,
    unpacked_docx,
    wq,
)

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

_HEX6_RE = re.compile(r"^[0-9A-Fa-f]{6}$")
_REVISION_HISTORY_TAGS = frozenset(
    {
        wq("del"),
        wq("pPrChange"),
        wq("rPrChange"),
        wq("tblPrChange"),
        wq("tcPrChange"),
        wq("sectPrChange"),
    }
)
_EXEMPLAR_LEAKAGE_PARTS = (
    "word/comments.xml",
    "word/commentsExtended.xml",
    "word/commentsIds.xml",
    "word/commentsExtensible.xml",
    "word/footnotes.xml",
    "word/endnotes.xml",
)


def _dxa_to_cm(raw: str | None, default: float) -> float:
    if raw is None:
        return default
    try:
        return round(int(raw) / DXA_PER_CM, 2)
    except ValueError:
        return default


def _dxa_to_pt(raw: str | None, default: float) -> float:
    if raw is None:
        return default
    try:
        return round(int(raw) / DXA_PER_PT, 2)
    except ValueError:
        return default


def _half_pt_to_pt(raw: str | None) -> float | None:
    if raw is None:
        return None
    try:
        val = int(raw)
        return round(val / 2.0, 2) if val > 0 else None
    except ValueError:
        return None


def _parse_int(raw: str | None) -> int | None:
    if raw is None:
        return None
    try:
        return int(raw)
    except ValueError:
        return None


def _is_bool_on(el: etree._Element | None) -> bool | None:
    if el is None:
        return None
    val = (el.get(wq("val")) or "").lower()
    return val not in ("0", "false", "none")


def _is_monochrome_hex(color: str) -> bool:
    s = color.strip().lstrip("#").upper()
    if not s or s == "AUTO":
        return True
    if not _HEX6_RE.match(s):
        return True
    r, g, b = int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)
    return max(r, g, b) <= 0x33 and (max(r, g, b) - min(r, g, b)) <= 8


def _extract_page_geometry(doc_root: etree._Element) -> PageGeometry:
    defaults = PageGeometry()
    body = doc_root.find(wq("body"))
    sect_pr = body.find(wq("sectPr")) if body is not None else None
    if sect_pr is None:
        all_sects = doc_root.findall(f".//{wq('sectPr')}")
        sect_pr = all_sects[-1] if all_sects else None
    if sect_pr is None:
        return defaults

    pg_sz = sect_pr.find(wq("pgSz"))
    pg_mar = sect_pr.find(wq("pgMar"))
    title_pg = sect_pr.find(wq("titlePg"))
    diff_first = bool(_is_bool_on(title_pg)) if title_pg is not None else False

    return PageGeometry(
        width_cm=_dxa_to_cm(pg_sz.get(wq("w")) if pg_sz is not None else None, defaults.width_cm),
        height_cm=_dxa_to_cm(pg_sz.get(wq("h")) if pg_sz is not None else None, defaults.height_cm),
        top_margin_cm=_dxa_to_cm(pg_mar.get(wq("top")) if pg_mar is not None else None, defaults.top_margin_cm),
        bottom_margin_cm=_dxa_to_cm(
            pg_mar.get(wq("bottom")) if pg_mar is not None else None, defaults.bottom_margin_cm
        ),
        left_margin_cm=_dxa_to_cm(pg_mar.get(wq("left")) if pg_mar is not None else None, defaults.left_margin_cm),
        right_margin_cm=_dxa_to_cm(
            pg_mar.get(wq("right")) if pg_mar is not None else None, defaults.right_margin_cm
        ),
        header_distance_cm=_dxa_to_cm(
            pg_mar.get(wq("header")) if pg_mar is not None else None, defaults.header_distance_cm
        ),
        footer_distance_cm=_dxa_to_cm(
            pg_mar.get(wq("footer")) if pg_mar is not None else None, defaults.footer_distance_cm
        ),
        different_first_page=diff_first,
    )


class _StyleIndex:
    def __init__(self, styles_root: etree._Element | None) -> None:
        self.by_id: dict[str, etree._Element] = {}
        self.by_name: dict[str, etree._Element] = {}
        self.default_rpr: etree._Element | None = None
        self.default_ppr: etree._Element | None = None
        if styles_root is None:
            return
        self.default_rpr = styles_root.find(f"{wq('docDefaults')}/{wq('rPrDefault')}/{wq('rPr')}")
        self.default_ppr = styles_root.find(f"{wq('docDefaults')}/{wq('pPrDefault')}/{wq('pPr')}")
        for st in styles_root.findall(wq("style")):
            sid = st.get(wq("styleId"))
            if sid:
                self.by_id[sid] = st
            nm = st.find(wq("name"))
            if nm is not None and nm.get(wq("val")):
                self.by_name[nm.get(wq("val"), "").lower()] = st

    def find(self, *candidates: str) -> etree._Element | None:
        for cand in candidates:
            if cand in self.by_id:
                return self.by_id[cand]
            low = cand.lower()
            if low in self.by_name:
                return self.by_name[low]
        return None

    def chain(self, st: etree._Element | None) -> list[etree._Element]:
        out: list[etree._Element] = []
        seen: set[str] = set()
        cur = st
        while cur is not None:
            sid = cur.get(wq("styleId")) or ""
            if sid and sid in seen:
                break
            if sid:
                seen.add(sid)
            out.append(cur)
            bo = cur.find(wq("basedOn"))
            next_id = bo.get(wq("val")) if bo is not None else None
            cur = self.by_id.get(next_id) if next_id else None
        return out

    def resolve_rpr_nodes(self, st: etree._Element | None) -> list[etree._Element]:
        nodes = [rpr for s in self.chain(st) if (rpr := s.find(wq("rPr"))) is not None]
        if self.default_rpr is not None:
            nodes.append(self.default_rpr)
        return nodes

    def resolve_ppr_nodes(self, st: etree._Element | None) -> list[etree._Element]:
        nodes = [ppr for s in self.chain(st) if (ppr := s.find(wq("pPr"))) is not None]
        if self.default_ppr is not None:
            nodes.append(self.default_ppr)
        return nodes


def _in_revision_history(el: etree._Element) -> bool:
    cur = el.getparent()
    while cur is not None:
        if cur.tag in _REVISION_HISTORY_TAGS:
            return True
        cur = cur.getparent()
    return False


def _parse_theme_fonts(theme_root: etree._Element | None) -> dict[str, str]:
    fonts: dict[str, str] = {}
    if theme_root is None:
        return fonts
    for kind in ("major", "minor"):
        grp = theme_root.find(f".//{{{A_NS}}}{kind}Font")
        if grp is None:
            continue
        latin_el = grp.find(f"{{{A_NS}}}latin")
        if latin_el is not None:
            tf = (latin_el.get("typeface") or "").strip()
            if tf:
                fonts[f"{kind}_latin"] = tf
        ea_tf = ""
        ea_el = grp.find(f"{{{A_NS}}}ea")
        if ea_el is not None:
            ea_tf = (ea_el.get("typeface") or "").strip()
        if not ea_tf:
            for script in ("Hans", "Hant", "Jpan"):
                for f_el in grp.findall(f"{{{A_NS}}}font"):
                    if f_el.get("script") == script:
                        cand = (f_el.get("typeface") or "").strip()
                        if cand:
                            ea_tf = cand
                            break
                if ea_tf:
                    break
        if ea_tf:
            fonts[f"{kind}_ea"] = ea_tf
        cs_el = grp.find(f"{{{A_NS}}}cs")
        if cs_el is not None:
            tf = (cs_el.get("typeface") or "").strip()
            if tf:
                fonts[f"{kind}_cs"] = tf
    return fonts


def _resolve_theme_font(theme_attr_val: str, theme_fonts: dict[str, str]) -> str | None:
    low = theme_attr_val.strip().lower()
    if low.startswith("major"):
        bucket = "major"
    elif low.startswith("minor"):
        bucket = "minor"
    else:
        return None
    if "eastasia" in low:
        return theme_fonts.get(f"{bucket}_ea")
    if "bidi" in low:
        return theme_fonts.get(f"{bucket}_cs") or theme_fonts.get(f"{bucket}_latin")
    return theme_fonts.get(f"{bucket}_latin")


def _resolve_font_attr(
    rpr_nodes: list[etree._Element],
    attrs: tuple[str, ...],
    *,
    theme_attrs: tuple[str, ...] = (),
    theme_fonts: dict[str, str] | None = None,
) -> str | None:
    for rpr in rpr_nodes:
        rf = rpr.find(wq("rFonts"))
        if rf is None:
            continue
        for attr in attrs:
            val = rf.get(wq(attr))
            if val:
                return val
        if theme_fonts:
            for t_attr in theme_attrs:
                t_val = rf.get(wq(t_attr))
                if t_val:
                    resolved = _resolve_theme_font(t_val, theme_fonts)
                    if resolved:
                        return resolved
    return None


def _resolve_size_pt(rpr_nodes: list[etree._Element]) -> float | None:
    for rpr in rpr_nodes:
        sz = rpr.find(wq("sz"))
        if sz is not None:
            pt = _half_pt_to_pt(sz.get(wq("val")))
            if pt is not None:
                return pt
    return None


def _resolve_color_hex(rpr_nodes: list[etree._Element]) -> str | None:
    for rpr in rpr_nodes:
        col = rpr.find(wq("color"))
        if col is not None:
            val = (col.get(wq("val")) or "").strip().lstrip("#").upper()
            if _HEX6_RE.match(val):
                return val
    return None


def _resolve_bool_rpr(rpr_nodes: list[etree._Element], tag: str) -> bool | None:
    for rpr in rpr_nodes:
        el = rpr.find(wq(tag))
        if el is not None:
            return _is_bool_on(el)
    return None


def _resolve_spacing(
    ppr_nodes: list[etree._Element],
    ref_size_pt: float,
) -> tuple[float | None, float | None, float | None]:
    before_pt: float | None = None
    after_pt: float | None = None
    line_mult: float | None = None

    for ppr in ppr_nodes:
        sp = ppr.find(wq("spacing"))
        if sp is None:
            continue
        if before_pt is None and sp.get(wq("before")) is not None:
            before_pt = _dxa_to_pt(sp.get(wq("before")), 0.0)
        if after_pt is None and sp.get(wq("after")) is not None:
            after_pt = _dxa_to_pt(sp.get(wq("after")), 0.0)
        if line_mult is None and sp.get(wq("line")) is not None:
            line_val = _parse_int(sp.get(wq("line")))
            if line_val is not None and line_val > 0:
                rule = (sp.get(wq("lineRule")) or "auto").lower()
                if rule == "auto":
                    line_mult = round(line_val / 240.0, 2)
                elif ref_size_pt > 0:
                    line_mult = round(max(1.0, min(3.0, (line_val / DXA_PER_PT) / ref_size_pt)), 2)

    return before_pt, after_pt, line_mult


def _extract_math_font(
    doc_root: etree._Element,
    settings_root: etree._Element | None,
    default: str,
) -> str:
    for rfonts in doc_root.findall(f".//{mq('oMath')}//{mq('r')}/{wq('rPr')}/{wq('rFonts')}"):
        for attr in ("ascii", "hAnsi"):
            val = rfonts.get(wq(attr))
            if val:
                return val
    if settings_root is not None:
        mf = settings_root.find(f".//{mq('mathFont')}")
        if mf is not None:
            val = mf.get(mq("val"))
            if val:
                return val
    return default


def _extract_font_stack(
    idx: _StyleIndex,
    doc_root: etree._Element,
    settings_root: etree._Element | None,
    theme_fonts: dict[str, str] | None = None,
) -> FontStack:
    defaults = FontStack()
    normal_rprs = idx.resolve_rpr_nodes(idx.find("Normal", "normal"))
    latin = (
        _resolve_font_attr(
            normal_rprs,
            ("ascii", "hAnsi"),
            theme_attrs=("asciiTheme", "hAnsiTheme"),
            theme_fonts=theme_fonts,
        )
        or defaults.latin
    )
    east_asia = (
        _resolve_font_attr(
            normal_rprs,
            ("eastAsia",),
            theme_attrs=("eastAsiaTheme",),
            theme_fonts=theme_fonts,
        )
        or defaults.east_asia
    )
    math_font = _extract_math_font(doc_root, settings_root, defaults.math)

    code_st = idx.find("SourceCode", "Source Code", "VerbatimChar", "Verbatim Char")
    mono = (
        _resolve_font_attr(
            idx.resolve_rpr_nodes(code_st),
            ("ascii", "hAnsi"),
            theme_attrs=("asciiTheme", "hAnsiTheme"),
            theme_fonts=theme_fonts,
        )
        if code_st is not None
        else None
    )

    return FontStack(
        latin=latin,
        east_asia=east_asia,
        math=math_font,
        mono=mono or latin,
        ci_latin_fallback=defaults.ci_latin_fallback,
        ci_east_asia_fallback=defaults.ci_east_asia_fallback,
        ci_math_fallback=defaults.ci_math_fallback,
    )


def _extract_heading_spec(
    idx: _StyleIndex,
    candidates: tuple[str, ...],
    default: HeadingSpec,
    body_size_pt: float,
    *,
    monochrome: bool = True,
) -> HeadingSpec:
    st = idx.find(*candidates)
    if st is None:
        return default

    rprs = idx.resolve_rpr_nodes(st)
    pprs = idx.resolve_ppr_nodes(st)

    size_pt = _resolve_size_pt(rprs) or default.size_pt
    bold = _resolve_bool_rpr(rprs, "b")
    italic = _resolve_bool_rpr(rprs, "i")
    before_pt, after_pt, line_mult = _resolve_spacing(pprs, size_pt or body_size_pt)
    color_hex = None if monochrome else _resolve_color_hex(rprs)

    bottom_border: int | None = None
    for ppr in pprs:
        pbdr = ppr.find(wq("pBdr"))
        if pbdr is None:
            continue
        bot = pbdr.find(wq("bottom"))
        if bot is not None:
            val = (bot.get(wq("val")) or "").lower()
            if val not in ("", "nil", "none"):
                bottom_border = _parse_int(bot.get(wq("sz")))
            break

    return HeadingSpec(
        size_pt=size_pt,
        bold=default.bold if bold is None else bold,
        italic=default.italic if italic is None else italic,
        space_before_pt=default.space_before_pt if before_pt is None else before_pt,
        space_after_pt=default.space_after_pt if after_pt is None else after_pt,
        line_spacing=default.line_spacing if line_mult is None else line_mult,
        bottom_border_eighth_pt=bottom_border,
        color_hex=color_hex,
    )


def _has_active_border(bdr_container: etree._Element | None, edge: str) -> bool:
    if bdr_container is None:
        return False
    el = bdr_container.find(wq(edge))
    if el is None:
        return False
    val = (el.get(wq("val")) or "").lower()
    return val not in ("", "nil", "none")


def _border_sz(bdr_container: etree._Element | None, edge: str) -> int | None:
    if not _has_active_border(bdr_container, edge):
        return None
    el = bdr_container.find(wq(edge))
    return _parse_int(el.get(wq("sz"))) if el is not None else None


def _row_first_font_pt(row: etree._Element) -> float | None:
    for r in row.findall(f".//{wq('r')}"):
        rpr = r.find(wq("rPr"))
        if rpr is not None:
            sz = rpr.find(wq("sz"))
            if sz is not None:
                pt = _half_pt_to_pt(sz.get(wq("val")))
                if pt is not None:
                    return pt
    return None


def _has_real_shading(root: etree._Element) -> bool:
    for shd in root.findall(f".//{wq('shd')}"):
        if _in_revision_history(shd):
            continue
        val = (shd.get(wq("val")) or "").lower()
        fill = (shd.get(wq("fill")) or "").strip().lstrip("#").upper()
        if val in ("nil", "none"):
            continue
        if fill in ("", "AUTO", "NONE", "FFFFFF") and val in ("", "clear"):
            continue
        return True
    return False


def _table_has_vertical_rules(tbl: etree._Element, idx: _StyleIndex | None = None) -> bool:
    tblpr = tbl.find(wq("tblPr"))
    tbl_bdrs = tblpr.find(wq("tblBorders")) if tblpr is not None else None
    for side in ("left", "right", "insideV"):
        if _has_active_border(tbl_bdrs, side):
            return True
    for bdrs in tbl.findall(f".//{wq('tcBorders')}"):
        if _has_active_border(bdrs, "left") or _has_active_border(bdrs, "right"):
            return True
    if idx is not None and tblpr is not None:
        tbl_style_el = tblpr.find(wq("tblStyle"))
        if tbl_style_el is not None:
            sid = tbl_style_el.get(wq("val"))
            st = idx.find(sid) if sid else None
            if st is not None:
                st_bdrs = st.find(f"{wq('tblPr')}/{wq('tblBorders')}")
                if st_bdrs is not None:
                    for side in ("left", "right", "insideV"):
                        if _has_active_border(st_bdrs, side):
                            override = tbl_bdrs.find(wq(side)) if tbl_bdrs is not None else None
                            ov_val = (override.get(wq("val")) or "").lower() if override is not None else ""
                            if ov_val not in ("nil", "none"):
                                return True
    return False


def _extract_booktabs(doc_root: etree._Element, idx: _StyleIndex | None = None) -> BooktabsSpec:
    defaults = BooktabsSpec()
    data_tables = [
        tbl
        for tbl in doc_root.findall(f".//{wq('tbl')}")
        if not is_equation_layout_table(tbl) and len(tbl.findall(wq("tr"))) >= 2
    ]
    if not data_tables:
        return defaults
    target_tbl = data_tables[0]

    rows = target_tbl.findall(wq("tr"))
    first_row = rows[0]
    second_row = rows[1]
    last_row = rows[-1]

    tbl_bdrs = target_tbl.find(f"{wq('tblPr')}/{wq('tblBorders')}")
    first_tcpr = first_row.find(f"{wq('tc')}/{wq('tcPr')}")
    second_tcpr = second_row.find(f"{wq('tc')}/{wq('tcPr')}")
    last_tcpr = last_row.find(f"{wq('tc')}/{wq('tcPr')}")

    first_bdrs = first_tcpr.find(wq("tcBorders")) if first_tcpr is not None else None
    second_bdrs = second_tcpr.find(wq("tcBorders")) if second_tcpr is not None else None
    last_bdrs = last_tcpr.find(wq("tcBorders")) if last_tcpr is not None else None

    top_sz = _border_sz(first_bdrs, "top") or _border_sz(tbl_bdrs, "top") or defaults.top_rule_eighth_pt
    mid_sz = (
        _border_sz(first_bdrs, "bottom")
        or _border_sz(second_bdrs, "top")
        or _border_sz(tbl_bdrs, "insideH")
        or defaults.mid_rule_eighth_pt
    )
    bot_sz = _border_sz(last_bdrs, "bottom") or _border_sz(tbl_bdrs, "bottom") or defaults.bottom_rule_eighth_pt

    body_pt = _row_first_font_pt(second_row) or defaults.body_font_pt
    header_pt = _row_first_font_pt(first_row) or body_pt

    tb_pad = defaults.cell_pad_tb_dxa
    lr_pad = defaults.cell_pad_lr_dxa
    if first_tcpr is not None:
        tcmar = first_tcpr.find(wq("tcMar"))
        if tcmar is not None:
            top_el = tcmar.find(wq("top"))
            left_el = tcmar.find(wq("left"))
            tb_pad = _parse_int(top_el.get(wq("w")) if top_el is not None else None) or tb_pad
            lr_pad = _parse_int(left_el.get(wq("w")) if left_el is not None else None) or lr_pad

    has_vertical = any(_table_has_vertical_rules(tbl, idx) for tbl in data_tables)
    has_shading = any(_has_real_shading(tbl) for tbl in data_tables)
    repeat_hdr = first_row.find(f"{wq('trPr')}/{wq('tblHeader')}") is not None
    cant_split = any(r.find(f"{wq('trPr')}/{wq('cantSplit')}") is not None for r in rows)

    return BooktabsSpec(
        top_rule_eighth_pt=top_sz,
        mid_rule_eighth_pt=mid_sz,
        bottom_rule_eighth_pt=bot_sz,
        header_font_pt=header_pt,
        body_font_pt=body_pt,
        cell_pad_tb_dxa=tb_pad,
        cell_pad_lr_dxa=lr_pad,
        forbid_vertical_rules=not has_vertical,
        forbid_shading=not has_shading,
        repeat_header_row=repeat_hdr,
        cant_split_rows=cant_split,
    )


def _collect_referenced_style_ids(
    content_roots: list[etree._Element],
    idx: _StyleIndex,
) -> set[str]:
    seeds: set[str] = {"Normal"}
    for root in content_roots:
        for tag_name in ("pStyle", "rStyle", "tblStyle"):
            for el in root.findall(f".//{wq(tag_name)}"):
                if _in_revision_history(el):
                    continue
                val = el.get(wq("val"))
                if val:
                    seeds.add(val)

    resolved: set[str] = set()
    for sid in seeds:
        for st in idx.chain(idx.by_id.get(sid)):
            st_id = st.get(wq("styleId"))
            if st_id:
                resolved.add(st_id)
    return resolved


def _is_document_monochrome(
    content_roots: list[etree._Element],
    styles_root: etree._Element | None,
    idx: _StyleIndex,
) -> bool:
    inspected: list[etree._Element] = list(content_roots)
    if styles_root is not None:
        doc_defaults = styles_root.find(wq("docDefaults"))
        if doc_defaults is not None:
            inspected.append(doc_defaults)
        ref_ids = _collect_referenced_style_ids(content_roots, idx)
        for st in styles_root.findall(wq("style")):
            if st.get(wq("styleId")) in ref_ids:
                inspected.append(st)

    for root in inspected:
        if _has_real_shading(root):
            return False
        for hl in root.findall(f".//{wq('highlight')}"):
            if _in_revision_history(hl):
                continue
            if (hl.get(wq("val")) or "").lower() not in ("", "none"):
                return False
        for col in root.findall(f".//{wq('color')}"):
            if _in_revision_history(col):
                continue
            val = col.get(wq("val"))
            if val and not _is_monochrome_hex(val):
                return False
            theme = col.get(wq("themeColor"))
            if theme and theme.lower() not in ("text1", "dk1"):
                return False
        for bdr_grp in ("pBdr", "tblBorders", "tcBorders", "pgBorders"):
            for grp in root.findall(f".//{wq(bdr_grp)}"):
                if _in_revision_history(grp):
                    continue
                for edge in grp:
                    val = (edge.get(wq("val")) or "").lower()
                    if val in ("", "nil", "none"):
                        continue
                    color = edge.get(wq("color"))
                    if color and not _is_monochrome_hex(color):
                        return False
                    theme = edge.get(wq("themeColor"))
                    if theme and theme.lower() not in ("text1", "dk1"):
                        return False
    return True


def _first_part_font_pt(roots: list[etree._Element]) -> float | None:
    for root in roots:
        for sz in root.findall(f".//{wq('r')}/{wq('rPr')}/{wq('sz')}"):
            pt = _half_pt_to_pt(sz.get(wq("val")))
            if pt is not None:
                return pt
    return None


def _clear_body_keep_sectpr(doc_root: etree._Element) -> None:
    body = doc_root.find(wq("body"))
    if body is None:
        return
    final_sect = body.find(wq("sectPr"))
    if final_sect is None:
        all_sects = body.findall(f".//{wq('sectPr')}")
        final_sect = all_sects[-1] if all_sects else None
        if final_sect is not None and final_sect.getparent() is not None:
            final_sect.getparent().remove(final_sect)

    for child in list(body):
        if child is not final_sect:
            body.remove(child)

    if final_sect is not None and final_sect.getparent() is not body:
        body.append(final_sect)


def _resolve_rel_target(rels_path: str, target: str) -> str | None:
    clean = target.split("#", 1)[0].strip()
    if not clean:
        return None
    if clean.startswith("/"):
        return posixpath.normpath(clean.lstrip("/"))
    if rels_path == "_rels/.rels":
        base_dir = ""
    elif "/_rels/" in rels_path:
        base_dir = rels_path.split("/_rels/", 1)[0]
    else:
        base_dir = posixpath.dirname(rels_path)
    joined = posixpath.join(base_dir, clean) if base_dir else clean
    return posixpath.normpath(joined)


def _prune_exemplar_leakage(staging: Path, doc_root: etree._Element) -> None:
    word_dir = staging / "word"
    deleted_parts: set[str] = set(_EXEMPLAR_LEAKAGE_PARTS)
    for rel_part in _EXEMPLAR_LEAKAGE_PARTS:
        part_file = staging / rel_part
        if part_file.is_file():
            part_file.unlink()
        part_rels = word_dir / "_rels" / f"{Path(rel_part).name}.rels"
        if part_rels.is_file():
            part_rels.unlink()

    remaining_doc_rids: set[str] = set()
    r_prefix = f"{{{R_NS}}}"
    for el in doc_root.iter():
        for attr_name, attr_val in el.attrib.items():
            if attr_name.startswith(r_prefix) and attr_val:
                remaining_doc_rids.add(attr_val)

    rel_tag = f"{{{PKG_REL_NS}}}Relationship"
    doc_rels_path = word_dir / "_rels" / "document.xml.rels"
    if doc_rels_path.is_file():
        doc_rels_root = parse_xml_bytes(doc_rels_path.read_bytes())
        for rel in list(doc_rels_root.findall(rel_tag)):
            target = rel.get("Target") or ""
            target_mode = (rel.get("TargetMode") or "").lower()
            rel_type = rel.get("Type") or ""
            rid = rel.get("Id") or ""
            resolved = (
                _resolve_rel_target("word/_rels/document.xml.rels", target)
                if target_mode != "external"
                else None
            )
            if resolved in deleted_parts or rel_type.endswith(
                ("/comments", "/commentsExtended", "/commentsIds", "/commentsExtensible", "/footnotes", "/endnotes")
            ):
                doc_rels_root.remove(rel)
            elif rel_type.endswith(("/hyperlink", "/image")) or (
                resolved is not None and resolved.startswith("word/media/")
            ):
                if rid not in remaining_doc_rids:
                    doc_rels_root.remove(rel)
        doc_rels_path.write_bytes(serialize_xml(doc_rels_root))

    referenced_targets: set[str] = set()
    for rels_file in staging.rglob("*.rels"):
        if not rels_file.is_file():
            continue
        rels_rel_posix = rels_file.relative_to(staging).as_posix()
        rels_root = parse_xml_bytes(rels_file.read_bytes())
        for rel in rels_root.findall(rel_tag):
            if (rel.get("TargetMode") or "").lower() == "external":
                continue
            resolved = _resolve_rel_target(rels_rel_posix, rel.get("Target") or "")
            if resolved is not None:
                referenced_targets.add(resolved)
                referenced_targets.add(urllib.parse.unquote(resolved))

    media_dir = word_dir / "media"
    if media_dir.is_dir():
        for media_file in list(media_dir.rglob("*")):
            if not media_file.is_file():
                continue
            arc_name = media_file.relative_to(staging).as_posix()
            if arc_name not in referenced_targets:
                media_file.unlink()
                deleted_parts.add(arc_name)

    ct_path = staging / "[Content_Types].xml"
    if ct_path.is_file():
        ct_root = parse_xml_bytes(ct_path.read_bytes())
        for ov in list(ct_root):
            if ov.tag.endswith("}Override") or ov.tag == "Override":
                part_name = (ov.get("PartName") or "").lstrip("/")
                if part_name in deleted_parts:
                    ct_root.remove(ov)
        ct_path.write_bytes(serialize_xml(ct_root))


def _extract_contract_from_staging(
    staging: Path,
    source_docx: Path,
    template_name: str,
) -> tuple[StyleContract, etree._Element, Path]:
    defaults = StyleContract(name=template_name, description="")
    word_dir = staging / "word"
    doc_path = word_dir / "document.xml"
    styles_path = word_dir / "styles.xml"
    settings_path = word_dir / "settings.xml"
    theme_path = word_dir / "theme" / "theme1.xml"

    doc_root = parse_xml_bytes(doc_path.read_bytes())
    styles_root = parse_xml_bytes(styles_path.read_bytes()) if styles_path.exists() else None
    settings_root = parse_xml_bytes(settings_path.read_bytes()) if settings_path.exists() else None
    theme_root = parse_xml_bytes(theme_path.read_bytes()) if theme_path.exists() else None

    header_roots = [parse_xml_bytes(p.read_bytes()) for p in sorted(word_dir.glob("header*.xml"))]
    footer_roots = [parse_xml_bytes(p.read_bytes()) for p in sorted(word_dir.glob("footer*.xml"))]

    idx = _StyleIndex(styles_root)
    theme_fonts = _parse_theme_fonts(theme_root)
    page = _extract_page_geometry(doc_root)
    fonts = _extract_font_stack(idx, doc_root, settings_root, theme_fonts=theme_fonts)

    normal_st = idx.find("Normal", "normal")
    normal_rprs = idx.resolve_rpr_nodes(normal_st)
    normal_pprs = idx.resolve_ppr_nodes(normal_st)

    body_size_pt = _resolve_size_pt(normal_rprs) or defaults.body_size_pt
    _, body_after_pt, body_line = _resolve_spacing(normal_pprs, body_size_pt)
    text_color_hex = _resolve_color_hex(normal_rprs) or defaults.text_color_hex

    content_roots = [doc_root, *header_roots, *footer_roots]
    monochrome = _is_document_monochrome(content_roots, styles_root, idx)

    h1 = _extract_heading_spec(idx, ("Heading1", "heading 1"), defaults.h1, body_size_pt, monochrome=monochrome)
    h2 = _extract_heading_spec(idx, ("Heading2", "heading 2"), defaults.h2, body_size_pt, monochrome=monochrome)
    h3 = _extract_heading_spec(idx, ("Heading3", "heading 3"), defaults.h3, body_size_pt, monochrome=monochrome)
    booktabs = _extract_booktabs(doc_root, idx)

    def _style_size(cands: tuple[str, ...], fallback: float) -> float:
        st = idx.find(*cands)
        if st is None:
            return fallback
        return _resolve_size_pt(idx.resolve_rpr_nodes(st)) or fallback

    title_size = _style_size(("Title", "title"), defaults.title_size_pt)
    subtitle_size = _style_size(("Subtitle", "subtitle"), defaults.subtitle_size_pt)
    abstract_size = _style_size(("Abstract", "abstract"), defaults.abstract_size_pt)
    caption_size = _style_size(("Caption", "TableCaption", "caption"), defaults.caption_size_pt)
    note_size = _style_size(("TableNote", "tablenote"), defaults.note_size_pt)
    header_size = _first_part_font_pt(header_roots) or _style_size(("Header", "header"), defaults.header_size_pt)
    footer_size = _first_part_font_pt(footer_roots) or _style_size(("Footer", "footer"), defaults.footer_size_pt)

    eq_num_w = min(defaults.equation_num_width_cm, round(page.content_width_cm * 0.25, 2))

    contract = StyleContract(
        name=template_name,
        description=f"Extracted template contract from {source_docx.name}.",
        monochrome=monochrome,
        text_color_hex=text_color_hex,
        body_size_pt=body_size_pt,
        body_line_spacing=body_line if body_line is not None else defaults.body_line_spacing,
        body_space_after_pt=body_after_pt if body_after_pt is not None else defaults.body_space_after_pt,
        title_size_pt=title_size,
        subtitle_size_pt=subtitle_size,
        abstract_size_pt=abstract_size,
        caption_size_pt=caption_size,
        note_size_pt=note_size,
        header_size_pt=header_size,
        footer_size_pt=footer_size,
        equation_num_width_cm=eq_num_w,
        page=page,
        fonts=fonts,
        booktabs=booktabs,
        h1=h1,
        h2=h2,
        h3=h3,
    )
    contract.validate()
    return contract, doc_root, doc_path


def extract_contract(source_docx: Path, *, name: str | None = None) -> StyleContract:
    if not source_docx.exists():
        raise FileNotFoundError(f"Source .docx does not exist: {source_docx}")
    template_name = (name if name is not None else source_docx.stem).strip() or "extracted"
    with unpacked_docx(source_docx) as staging:
        contract, _, _ = _extract_contract_from_staging(staging, source_docx, template_name)
    return contract


def extract_template(
    source_docx: Path,
    output_dir: Path,
    *,
    name: str | None = None,
) -> tuple[Path, Path]:
    if not source_docx.exists():
        raise FileNotFoundError(f"Source .docx does not exist: {source_docx}")

    template_name = (name if name is not None else source_docx.stem).strip()
    if not template_name:
        raise ValueError("Template name must not be empty.")

    with unpacked_docx(source_docx) as staging:
        contract, doc_root, doc_path = _extract_contract_from_staging(staging, source_docx, template_name)

        output_dir.mkdir(parents=True, exist_ok=True)
        contract_json_path = output_dir / f"{template_name}.json"
        reference_docx_path = output_dir / f"{template_name}.docx"

        contract_json_path.write_text(contract.to_json() + "\n", encoding="utf-8")

        _clear_body_keep_sectpr(doc_root)
        doc_path.write_bytes(serialize_xml(doc_root))
        _prune_exemplar_leakage(staging, doc_root)
        pack_docx_atomic(staging, reference_docx_path)

    return contract_json_path, reference_docx_path
