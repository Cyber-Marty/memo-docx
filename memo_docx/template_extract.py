"""Extract a StyleContract JSON and clean reference .docx from an exemplar .docx."""

from __future__ import annotations

import re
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
    is_equation_layout_table,
    mq,
    pack_docx_atomic,
    parse_xml_bytes,
    serialize_xml,
    unpacked_docx,
    wq,
)

_HEX6_RE = re.compile(r"^[0-9A-Fa-f]{6}$")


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
    """Lookup styles by styleId or lowercased display name with basedOn resolution."""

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


def _resolve_font_attr(rpr_nodes: list[etree._Element], attrs: tuple[str, ...]) -> str | None:
    for rpr in rpr_nodes:
        rf = rpr.find(wq("rFonts"))
        if rf is None:
            continue
        for attr in attrs:
            val = rf.get(wq(attr))
            if val:
                return val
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
) -> FontStack:
    defaults = FontStack()
    normal_rprs = idx.resolve_rpr_nodes(idx.find("Normal", "normal"))
    latin = _resolve_font_attr(normal_rprs, ("ascii", "hAnsi")) or defaults.latin
    east_asia = _resolve_font_attr(normal_rprs, ("eastAsia",)) or defaults.east_asia
    math_font = _extract_math_font(doc_root, settings_root, defaults.math)

    code_st = idx.find("SourceCode", "Source Code", "VerbatimChar", "Verbatim Char")
    mono = _resolve_font_attr(idx.resolve_rpr_nodes(code_st), ("ascii", "hAnsi")) if code_st is not None else None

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
    )


def _border_sz(bdr_container: etree._Element | None, edge: str) -> int | None:
    if bdr_container is None:
        return None
    el = bdr_container.find(wq(edge))
    if el is None:
        return None
    val = (el.get(wq("val")) or "").lower()
    if val in ("", "nil", "none"):
        return None
    return _parse_int(el.get(wq("sz")))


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
        val = (shd.get(wq("val")) or "").lower()
        fill = (shd.get(wq("fill")) or "").strip().lstrip("#").upper()
        if val in ("nil", "none"):
            continue
        if fill in ("", "AUTO", "NONE", "FFFFFF") and val in ("", "clear"):
            continue
        return True
    return False


def _extract_booktabs(doc_root: etree._Element) -> BooktabsSpec:
    defaults = BooktabsSpec()
    target_tbl: etree._Element | None = None
    for tbl in doc_root.findall(f".//{wq('tbl')}"):
        if is_equation_layout_table(tbl):
            continue
        if len(tbl.findall(wq("tr"))) >= 2:
            target_tbl = tbl
            break

    if target_tbl is None:
        return defaults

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

    has_vertical = False
    if _border_sz(tbl_bdrs, "left") or _border_sz(tbl_bdrs, "right") or _border_sz(tbl_bdrs, "insideV"):
        has_vertical = True
    if not has_vertical:
        for bdrs in target_tbl.findall(f".//{wq('tcBorders')}"):
            if _border_sz(bdrs, "left") or _border_sz(bdrs, "right"):
                has_vertical = True
                break

    has_shading = _has_real_shading(target_tbl)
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


def _is_document_monochrome(roots: list[etree._Element]) -> bool:
    for root in roots:
        if _has_real_shading(root):
            return False
        for hl in root.findall(f".//{wq('highlight')}"):
            if (hl.get(wq("val")) or "").lower() not in ("", "none"):
                return False
        for col in root.findall(f".//{wq('color')}"):
            val = col.get(wq("val"))
            if val and not _is_monochrome_hex(val):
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


def extract_template(
    source_docx: Path,
    output_dir: Path,
    *,
    name: str | None = None,
) -> tuple[Path, Path]:
    """Extract a validated StyleContract JSON and clean empty-body reference .docx."""
    if not source_docx.exists():
        raise FileNotFoundError(f"Source .docx does not exist: {source_docx}")

    template_name = (name if name is not None else source_docx.stem).strip()
    if not template_name:
        raise ValueError("Template name must not be empty.")

    defaults = StyleContract(name=template_name, description="")

    with unpacked_docx(source_docx) as staging:
        word_dir = staging / "word"
        doc_path = word_dir / "document.xml"
        styles_path = word_dir / "styles.xml"
        settings_path = word_dir / "settings.xml"

        doc_root = parse_xml_bytes(doc_path.read_bytes())
        styles_root = parse_xml_bytes(styles_path.read_bytes()) if styles_path.exists() else None
        settings_root = parse_xml_bytes(settings_path.read_bytes()) if settings_path.exists() else None

        header_roots = [parse_xml_bytes(p.read_bytes()) for p in sorted(word_dir.glob("header*.xml"))]
        footer_roots = [parse_xml_bytes(p.read_bytes()) for p in sorted(word_dir.glob("footer*.xml"))]

        idx = _StyleIndex(styles_root)
        page = _extract_page_geometry(doc_root)
        fonts = _extract_font_stack(idx, doc_root, settings_root)

        normal_st = idx.find("Normal", "normal")
        normal_rprs = idx.resolve_rpr_nodes(normal_st)
        normal_pprs = idx.resolve_ppr_nodes(normal_st)

        body_size_pt = _resolve_size_pt(normal_rprs) or defaults.body_size_pt
        _, body_after_pt, body_line = _resolve_spacing(normal_pprs, body_size_pt)
        text_color_hex = _resolve_color_hex(normal_rprs) or defaults.text_color_hex

        color_check_roots = [doc_root, *header_roots, *footer_roots]
        if styles_root is not None:
            color_check_roots.append(styles_root)
        monochrome = _is_document_monochrome(color_check_roots)

        h1 = _extract_heading_spec(idx, ("Heading1", "heading 1"), defaults.h1, body_size_pt)
        h2 = _extract_heading_spec(idx, ("Heading2", "heading 2"), defaults.h2, body_size_pt)
        h3 = _extract_heading_spec(idx, ("Heading3", "heading 3"), defaults.h3, body_size_pt)
        booktabs = _extract_booktabs(doc_root)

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

        output_dir.mkdir(parents=True, exist_ok=True)
        contract_json_path = output_dir / f"{template_name}.json"
        reference_docx_path = output_dir / f"{template_name}.docx"

        contract_json_path.write_text(contract.to_json() + "\n", encoding="utf-8")

        _clear_body_keep_sectpr(doc_root)
        doc_path.write_bytes(serialize_xml(doc_root))
        pack_docx_atomic(staging, reference_docx_path)

    return contract_json_path, reference_docx_path
