from __future__ import annotations

import copy
import os
import re
import shutil
import tempfile
import zipfile
from contextlib import contextmanager
from pathlib import Path
from typing import Iterable, Iterator, Sequence

from lxml import etree

from memo_docx.models import (
    FontStack,
    HeadingSpec,
    StyleContract,
    cm_to_dxa,
    pt_to_dxa,
    pt_to_half_pt,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XML_NS = "http://www.w3.org/XML/1998/namespace"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

NSMAP = {"w": W_NS, "m": M_NS, "r": R_NS}


def wq(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def mq(tag: str) -> str:
    return f"{{{M_NS}}}{tag}"


def rq(tag: str) -> str:
    return f"{{{R_NS}}}{tag}"


def xmlq(tag: str) -> str:
    return f"{{{XML_NS}}}{tag}"


def _build_order_map(tags: tuple[str, ...]) -> dict[str, int]:
    return {wq(tag): idx for idx, tag in enumerate(tags)}


# ECMA-376 Part 1 <xsd:sequence> child orders for property containers (*PrChange always last).
_SCHEMA_CHILD_ORDER: dict[str, dict[str, int]] = {
    wq("pPr"): _build_order_map(
        (
            "pStyle",
            "keepNext",
            "keepLines",
            "pageBreakBefore",
            "framePr",
            "widowControl",
            "numPr",
            "suppressLineNumbers",
            "pBdr",
            "shd",
            "tabs",
            "suppressAutoHyphens",
            "kinsoku",
            "wordWrap",
            "overflowPunct",
            "topLinePunct",
            "autoSpaceDE",
            "autoSpaceDN",
            "bidi",
            "adjustRightInd",
            "snapToGrid",
            "spacing",
            "ind",
            "contextualSpacing",
            "mirrorIndents",
            "suppressOverlap",
            "jc",
            "textDirection",
            "textAlignment",
            "textboxTightWrap",
            "outlineLvl",
            "divId",
            "cnfStyle",
            "rPr",
            "sectPr",
            "pPrChange",
        )
    ),
    wq("rPr"): _build_order_map(
        (
            "ins",
            "del",
            "moveFrom",
            "moveTo",
            "rStyle",
            "rFonts",
            "b",
            "bCs",
            "i",
            "iCs",
            "caps",
            "smallCaps",
            "strike",
            "dstrike",
            "outline",
            "shadow",
            "emboss",
            "imprint",
            "noProof",
            "snapToGrid",
            "vanish",
            "webHidden",
            "color",
            "spacing",
            "w",
            "kern",
            "position",
            "sz",
            "szCs",
            "highlight",
            "u",
            "effect",
            "bdr",
            "shd",
            "fitText",
            "vertAlign",
            "rtl",
            "cs",
            "em",
            "lang",
            "eastAsianLayout",
            "specVanish",
            "oMath",
            "rPrChange",
        )
    ),
    wq("sectPr"): _build_order_map(
        (
            "headerReference",
            "footerReference",
            "footnotePr",
            "endnotePr",
            "type",
            "pgSz",
            "pgMar",
            "paperSrc",
            "pgBorders",
            "lnNumType",
            "pgNumType",
            "cols",
            "formProt",
            "vAlign",
            "noEndnote",
            "titlePg",
            "textDirection",
            "bidi",
            "rtlGutter",
            "docGrid",
            "printerSettings",
            "sectPrChange",
        )
    ),
    wq("tblPr"): _build_order_map(
        (
            "tblStyle",
            "tblpPr",
            "tblOverlap",
            "bidiVisual",
            "tblStyleRowBandSize",
            "tblStyleColBandSize",
            "tblW",
            "jc",
            "tblCellSpacing",
            "tblInd",
            "tblBorders",
            "shd",
            "tblLayout",
            "tblCellMar",
            "tblLook",
            "tblCaption",
            "tblDescription",
            "tblPrChange",
        )
    ),
    wq("tcPr"): _build_order_map(
        (
            "cnfStyle",
            "tcW",
            "gridSpan",
            "hMerge",
            "vMerge",
            "tcBorders",
            "shd",
            "noWrap",
            "tcMar",
            "textDirection",
            "tcFitText",
            "vAlign",
            "hideMark",
            "headers",
            "cellIns",
            "cellDel",
            "cellMerge",
            "tcPrChange",
        )
    ),
}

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
_EQ_NUM_VISIBLE_RE = re.compile(
    r"^(?:(?:Eq\.|式)\s*)?(?:\(\s*[A-Za-z0-9.\-]+\s*\)|\[\s*[A-Za-z0-9.\-]+\s*\])$",
    re.IGNORECASE,
)


def _has_revision_ancestor(el: etree._Element) -> bool:
    cur = el.getparent()
    while cur is not None:
        if cur.tag in _REVISION_ANCESTOR_TAGS:
            return True
        cur = cur.getparent()
    return False


def get_or_add(parent: etree._Element, qname: str, *, insert_first: bool = False) -> etree._Element:
    child = parent.find(qname)
    if child is not None:
        return child
    child = etree.Element(qname)
    order_map = _SCHEMA_CHILD_ORDER.get(parent.tag)
    if order_map is not None and qname in order_map:
        target_rank = order_map[qname]
        for idx, existing in enumerate(parent):
            existing_rank = order_map.get(existing.tag)
            if existing_rank is not None and existing_rank > target_rank:
                parent.insert(idx, child)
                return child
        parent.append(child)
        return child
    if insert_first:
        parent.insert(0, child)
    else:
        parent.append(child)
    return child


def parse_xml_bytes(data: bytes) -> etree._Element:
    parser = etree.XMLParser(remove_blank_text=False, resolve_entities=False)
    return etree.fromstring(data, parser=parser)


def serialize_xml(root: etree._Element) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


@contextmanager
def unpacked_docx(docx_path: Path) -> Iterator[Path]:
    staging = Path(tempfile.mkdtemp(prefix="memo_docx_unpack_"))
    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            zf.extractall(staging)
        yield staging
    finally:
        shutil.rmtree(staging, ignore_errors=True)


def pack_docx_atomic(staging_dir: Path, output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".memo_docx_", suffix=".docx", dir=str(output_path.parent))
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        files = sorted(p for p in staging_dir.rglob("*") if p.is_file())
        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for fpath in files:
                arcname = fpath.relative_to(staging_dir).as_posix()
                zf.write(fpath, arcname)
        os.replace(tmp_path, output_path)
    finally:
        if tmp_path.exists():
            tmp_path.unlink(missing_ok=True)


def set_rfonts(
    rpr: etree._Element,
    latin: str,
    east_asia: str,
    *,
    cs: str | None = None,
) -> etree._Element:
    rfonts = get_or_add(rpr, wq("rFonts"), insert_first=True)
    rfonts.set(wq("ascii"), latin)
    rfonts.set(wq("hAnsi"), latin)
    rfonts.set(wq("cs"), cs or latin)
    rfonts.set(wq("eastAsia"), east_asia)
    for theme_attr in ("asciiTheme", "hAnsiTheme", "cstheme", "eastAsiaTheme"):
        rfonts.attrib.pop(wq(theme_attr), None)
    return rfonts


def set_run_props(
    rpr: etree._Element,
    fonts: FontStack,
    *,
    size_pt: float | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    color_hex: str | None = None,
    use_math_font: bool = False,
    use_mono_font: bool = False,
) -> None:
    latin = fonts.math if use_math_font else (fonts.mono if use_mono_font else fonts.latin)
    set_rfonts(rpr, latin, fonts.east_asia)
    if bold is not None:
        existing_b = rpr.find(wq("b"))
        if bold:
            b_el = get_or_add(rpr, wq("b"))
            b_el.attrib.pop(wq("val"), None)
        elif existing_b is not None:
            rpr.remove(existing_b)
    if italic is not None:
        existing_i = rpr.find(wq("i"))
        if italic:
            i_el = get_or_add(rpr, wq("i"))
            i_el.attrib.pop(wq("val"), None)
        elif existing_i is not None:
            rpr.remove(existing_i)
    if color_hex is not None:
        col = get_or_add(rpr, wq("color"))
        col.set(wq("val"), color_hex.upper())
        col.attrib.pop(wq("themeColor"), None)
        col.attrib.pop(wq("themeShade"), None)
        col.attrib.pop(wq("themeTint"), None)
    if size_pt is not None:
        half = str(pt_to_half_pt(size_pt))
        sz = get_or_add(rpr, wq("sz"))
        sz.set(wq("val"), half)
        sz_cs = get_or_add(rpr, wq("szCs"))
        sz_cs.set(wq("val"), half)


def set_p_spacing(
    ppr: etree._Element,
    *,
    before_pt: float | None = None,
    after_pt: float | None = None,
    line_multiple: float | None = None,
) -> etree._Element:
    sp = get_or_add(ppr, wq("spacing"))
    if before_pt is not None:
        sp.set(wq("before"), str(pt_to_dxa(before_pt)))
    if after_pt is not None:
        sp.set(wq("after"), str(pt_to_dxa(after_pt)))
    if line_multiple is not None:
        sp.set(wq("line"), str(int(round(line_multiple * 240.0))))
        sp.set(wq("lineRule"), "auto")
    return sp


def set_p_border(
    ppr: etree._Element,
    edge: str,
    sz_eighth_pt: int,
    color_hex: str = "000000",
    space_pt: int = 3,
) -> None:
    pbdr = get_or_add(ppr, wq("pBdr"))
    el = get_or_add(pbdr, wq(edge))
    el.set(wq("val"), "single")
    el.set(wq("sz"), str(sz_eighth_pt))
    el.set(wq("space"), str(space_pt))
    el.set(wq("color"), color_hex.upper())


def ensure_settings_update_fields(settings_root: etree._Element) -> None:
    upd = settings_root.find(wq("updateFields"))
    if upd is None:
        upd = etree.SubElement(settings_root, wq("updateFields"))
    upd.set(wq("val"), "true")


def build_complex_field_runs(
    instr: str,
    cached_text: str = "",
    *,
    fonts: FontStack | None = None,
    size_pt: float | None = None,
    color_hex: str | None = None,
    dirty: bool = True,
) -> list[etree._Element]:
    def _mk_r() -> etree._Element:
        r = etree.Element(wq("r"))
        if fonts is not None:
            rpr = etree.SubElement(r, wq("rPr"))
            set_run_props(rpr, fonts, size_pt=size_pt, color_hex=color_hex)
        return r

    r_begin = _mk_r()
    fc_begin = etree.SubElement(r_begin, wq("fldChar"))
    fc_begin.set(wq("fldCharType"), "begin")
    if dirty:
        fc_begin.set(wq("dirty"), "true")

    r_instr = _mk_r()
    it = etree.SubElement(r_instr, wq("instrText"))
    it.set(xmlq("space"), "preserve")
    it.text = f" {instr.strip()} "

    r_sep = _mk_r()
    fc_sep = etree.SubElement(r_sep, wq("fldChar"))
    fc_sep.set(wq("fldCharType"), "separate")

    runs = [r_begin, r_instr, r_sep]
    if cached_text:
        r_val = _mk_r()
        t = etree.SubElement(r_val, wq("t"))
        if cached_text[0] == " " or cached_text[-1] == " ":
            t.set(xmlq("space"), "preserve")
        t.text = cached_text
        runs.append(r_val)

    r_end = _mk_r()
    fc_end = etree.SubElement(r_end, wq("fldChar"))
    fc_end.set(wq("fldCharType"), "end")
    runs.append(r_end)
    return runs


def build_bookmark_pair(bm_id: int, name: str) -> tuple[etree._Element, etree._Element]:
    start = etree.Element(wq("bookmarkStart"))
    start.set(wq("id"), str(bm_id))
    start.set(wq("name"), name)
    end = etree.Element(wq("bookmarkEnd"))
    end.set(wq("id"), str(bm_id))
    return start, end


def is_equation_layout_table(tbl: etree._Element) -> bool:
    rows = tbl.findall(wq("tr"))
    if len(rows) != 1:
        return False
    cells = rows[0].findall(wq("tc"))
    if len(cells) != 2:
        return False
    if cells[0].find(f".//{wq('tbl')}") is not None:
        return False
    has_math = (
        cells[0].find(f".//{mq('oMathPara')}") is not None
        or cells[0].find(f".//{mq('oMath')}") is not None
    )
    if not has_math:
        return False

    instr_texts = [it.text or "" for it in cells[1].findall(f".//{wq('instrText')}")]
    instr_texts.extend(fs.get(wq("instr")) or "" for fs in cells[1].findall(f".//{wq('fldSimple')}"))
    combined_instr = " ".join(instr_texts)
    if "SEQ" in combined_instr and "Equation" in combined_instr:
        return True

    vis = "".join(t.text or "" for t in cells[1].findall(f".//{wq('t')}")).strip()
    return bool(_EQ_NUM_VISIBLE_RE.match(vis))


def section_content_width_dxa_for_table(
    tbl: etree._Element,
    doc_root: etree._Element,
    contract: StyleContract,
) -> int:
    body = doc_root.find(wq("body"))
    if body is None:
        return contract.page.content_width_dxa

    top_el = tbl
    while top_el.getparent() is not None and top_el.getparent() is not body:
        top_el = top_el.getparent()

    sect_pr: etree._Element | None = None
    if top_el.getparent() is body:
        for sib in top_el.itersiblings():
            if sib.tag == wq("sectPr"):
                sect_pr = sib
                break
            if sib.tag == wq("p"):
                ppr = sib.find(wq("pPr"))
                cand = ppr.find(wq("sectPr")) if ppr is not None else None
                if cand is not None:
                    sect_pr = cand
                    break
            else:
                for ppr in sib.findall(f".//{wq('pPr')}"):
                    if _has_revision_ancestor(ppr):
                        continue
                    cand = ppr.find(wq("sectPr"))
                    if cand is not None:
                        sect_pr = cand
                        break
                if sect_pr is not None:
                    break

    if sect_pr is None:
        sect_pr = body.find(wq("sectPr"))

    if sect_pr is not None:
        pg_sz = sect_pr.find(wq("pgSz"))
        pg_mar = sect_pr.find(wq("pgMar"))
        if pg_sz is not None and pg_mar is not None:
            try:
                pg_w = int(pg_sz.get(wq("w")) or 0)
                left = int(pg_mar.get(wq("left")) or 0)
                right = int(pg_mar.get(wq("right")) or 0)
                if pg_w > 0 and (left + right) > 0 and pg_w > (left + right):
                    return pg_w - left - right
            except ValueError:
                pass
    return contract.page.content_width_dxa


def _strip_element(parent: etree._Element, qname: str) -> None:
    for child in list(parent.findall(qname)):
        parent.remove(child)


def _tc_grid_span(tc: etree._Element) -> int:
    tcpr = tc.find(wq("tcPr"))
    if tcpr is None:
        return 1
    span_el = tcpr.find(wq("gridSpan"))
    if span_el is None:
        return 1
    try:
        return max(1, int(span_el.get(wq("val")) or 1))
    except ValueError:
        return 1


def _vmerge_state(tc: etree._Element) -> str | None:
    tcpr = tc.find(wq("tcPr"))
    if tcpr is None:
        return None
    vm = tcpr.find(wq("vMerge"))
    if vm is None:
        return None
    val = (vm.get(wq("val")) or "").strip().lower()
    return "restart" if val == "restart" else "continue"


def _nested_cell_content_width_dxa(enclosing_tc: etree._Element, contract: StyleContract) -> int:
    bt = contract.booktabs
    tcpr = enclosing_tc.find(wq("tcPr"))
    parent_w: int | None = None

    if tcpr is not None:
        tcw = tcpr.find(wq("tcW"))
        if tcw is not None:
            wtype = (tcw.get(wq("type")) or "dxa").lower()
            if wtype in ("", "dxa"):
                try:
                    val = int(tcw.get(wq("w")) or 0)
                    if val > 0:
                        parent_w = val
                except ValueError:
                    pass

    if parent_w is None:
        tr = enclosing_tc.getparent()
        outer_tbl = tr.getparent() if tr is not None else None
        if tr is not None and outer_tbl is not None and outer_tbl.tag == wq("tbl"):
            tbl_grid = outer_tbl.find(wq("tblGrid"))
            if tbl_grid is not None:
                gcs = tbl_grid.findall(wq("gridCol"))
                col_cursor = 0
                for tc in tr.findall(wq("tc")):
                    span = _tc_grid_span(tc)
                    if tc is enclosing_tc:
                        try:
                            w_sum = sum(int(gc.get(wq("w")) or 0) for gc in gcs[col_cursor : col_cursor + span])
                            if w_sum > 0:
                                parent_w = w_sum
                        except ValueError:
                            pass
                        break
                    col_cursor += span

    if parent_w is None:
        parent_w = contract.page.content_width_dxa

    lr_pad: int | None = None
    if tcpr is not None:
        tcmar = tcpr.find(wq("tcMar"))
        if tcmar is not None:
            side_vals: list[int] = []
            for side in ("left", "right"):
                el = tcmar.find(wq(side))
                if el is not None and (el.get(wq("type")) or "dxa").lower() in ("", "dxa"):
                    try:
                        side_vals.append(int(el.get(wq("w")) or 0))
                    except ValueError:
                        side_vals.append(bt.cell_pad_lr_dxa)
                else:
                    side_vals.append(bt.cell_pad_lr_dxa)
            lr_pad = sum(side_vals)

    if lr_pad is None:
        lr_pad = 2 * bt.cell_pad_lr_dxa

    return max(parent_w - lr_pad, 900)


def _set_cell_margins(tcpr: etree._Element, tb_dxa: int, lr_dxa: int) -> None:
    _strip_element(tcpr, wq("tcMar"))
    tcmar = get_or_add(tcpr, wq("tcMar"))
    for side, val in (("top", tb_dxa), ("left", lr_dxa), ("bottom", tb_dxa), ("right", lr_dxa)):
        el = etree.SubElement(tcmar, wq(side))
        el.set(wq("w"), str(val))
        el.set(wq("type"), "dxa")


def _set_cell_borders(
    tcpr: etree._Element,
    *,
    top_sz: int | None,
    bot_sz: int | None,
    color_hex: str,
    forbid_vertical_rules: bool = True,
) -> None:
    existing_bdrs = tcpr.find(wq("tcBorders"))
    preserved_vertical: dict[str, etree._Element] = {}
    if not forbid_vertical_rules and existing_bdrs is not None:
        for side in ("left", "right"):
            el = existing_bdrs.find(wq(side))
            if el is not None:
                preserved_vertical[side] = copy.deepcopy(el)

    _strip_element(tcpr, wq("tcBorders"))
    bdrs = get_or_add(tcpr, wq("tcBorders"))
    for side in ("top", "left", "bottom", "right"):
        if side in ("left", "right"):
            if forbid_vertical_rules:
                el = etree.SubElement(bdrs, wq(side))
                el.set(wq("val"), "nil")
            elif side in preserved_vertical:
                bdrs.append(preserved_vertical[side])
            continue
        sz = top_sz if side == "top" else bot_sz
        el = etree.SubElement(bdrs, wq(side))
        if sz is not None:
            el.set(wq("val"), "single")
            el.set(wq("sz"), str(sz))
            el.set(wq("space"), "0")
            el.set(wq("color"), color_hex.upper())
        else:
            el.set(wq("val"), "nil")


def _infer_col_widths_dxa(tbl: etree._Element, target_total_dxa: int, ncols: int) -> list[int]:
    if ncols <= 0:
        return []
    existing: list[int] = []
    tbl_grid = tbl.find(wq("tblGrid"))
    if tbl_grid is not None:
        gcs = tbl_grid.findall(wq("gridCol"))
        if len(gcs) == ncols:
            parsed = [int(gc.get(wq("w")) or 0) for gc in gcs]
            is_uniform_default = ncols >= 2 and (max(parsed) - min(parsed) <= max(4, int(max(parsed) * 0.015)))
            if all(w > 0 for w in parsed) and not is_uniform_default:
                existing = parsed

    if not existing:
        rows = tbl.findall(wq("tr"))
        char_weights = [1.0] * ncols
        for row in rows[:30]:
            col_cursor = 0
            for tc in row.findall(wq("tc")):
                span = _tc_grid_span(tc)
                if col_cursor >= ncols:
                    break
                txt = "".join(
                    t.text or ""
                    for p in tc.findall(wq("p"))
                    for t in p.findall(f".//{wq('t')}")
                ).strip()
                weight = sum(1.75 if ord(ch) > 127 else 1.0 for ch in txt)
                per_col = min(weight / span, 48.0)
                for col_i in range(col_cursor, min(col_cursor + span, ncols)):
                    char_weights[col_i] = max(char_weights[col_i], per_col)
                col_cursor += span
        existing = [max(int(round((w + 2.5) * 100)), 100) for w in char_weights]

    total = sum(existing)
    if total <= 0:
        base = target_total_dxa // ncols
        widths = [base] * ncols
        widths[-1] += target_total_dxa - sum(widths)
        return widths

    min_col = min(max(int(target_total_dxa * 0.06), 450), max(target_total_dxa // ncols, 1))
    raw = [max(int(round(target_total_dxa * (w / total))), min_col) for w in existing]
    diff = target_total_dxa - sum(raw)
    widest_idx = max(range(ncols), key=lambda i: raw[i])
    raw[widest_idx] += diff
    return raw


def _looks_numeric(text: str) -> bool:
    s = text.strip().replace(",", "").replace("%", "").replace("+", "").replace("-", "").replace("−", "").replace("±", "")
    if not s or s in ("—", "-", "N/A", "NaN"):
        return False
    cleaned = s.replace(".", "", 1).replace("e", "", 1).replace("E", "", 1)
    return cleaned.isdigit()


def apply_booktabs_to_table(
    tbl: etree._Element,
    contract: StyleContract,
    *,
    col_widths_cm: Sequence[float] | None = None,
    right_align_cols: Iterable[int] | None = None,
    auto_align_numeric: bool = True,
) -> None:
    rows = tbl.findall(wq("tr"))
    if not rows:
        return
    ncols = max(sum(_tc_grid_span(tc) for tc in r.findall(wq("tc"))) for r in rows)
    if ncols == 0:
        return

    bt = contract.booktabs
    color_hex = contract.text_color_hex

    enclosing_tc: etree._Element | None = None
    cur = tbl.getparent()
    while cur is not None:
        if cur.tag == wq("tc"):
            enclosing_tc = cur
            break
        cur = cur.getparent()

    if enclosing_tc is not None:
        target_dxa = _nested_cell_content_width_dxa(enclosing_tc, contract)
    else:
        root = tbl.getroottree().getroot()
        if root is not None and root.tag == wq("document"):
            target_dxa = section_content_width_dxa_for_table(tbl, root, contract)
        else:
            target_dxa = contract.page.content_width_dxa

    if col_widths_cm is not None:
        widths_dxa = [cm_to_dxa(w) for w in col_widths_cm]
        if len(widths_dxa) == ncols:
            widths_dxa[-1] += target_dxa - sum(widths_dxa)
    else:
        widths_dxa = _infer_col_widths_dxa(tbl, target_dxa, ncols)

    tblpr = get_or_add(tbl, wq("tblPr"), insert_first=True)
    preserved_tbl_vertical: dict[str, etree._Element] = {}
    if not bt.forbid_vertical_rules:
        existing_tbl_bdrs = tblpr.find(wq("tblBorders"))
        if existing_tbl_bdrs is not None:
            for side in ("left", "right", "insideV"):
                el = existing_tbl_bdrs.find(wq(side))
                if el is not None:
                    preserved_tbl_vertical[side] = copy.deepcopy(el)

    _strip_element(tblpr, wq("tblStyle"))
    if bt.forbid_shading or contract.monochrome:
        _strip_element(tblpr, wq("shd"))
    _strip_element(tblpr, wq("tblBorders"))
    _strip_element(tblpr, wq("tblW"))
    _strip_element(tblpr, wq("tblLayout"))
    _strip_element(tblpr, wq("jc"))
    _strip_element(tblpr, wq("tblInd"))

    tblw = get_or_add(tblpr, wq("tblW"))
    tblw.set(wq("w"), str(sum(widths_dxa)))
    tblw.set(wq("type"), "dxa")
    jc = get_or_add(tblpr, wq("jc"))
    jc.set(wq("val"), "center")
    borders = get_or_add(tblpr, wq("tblBorders"))
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        if side in ("top", "bottom", "insideH") or bt.forbid_vertical_rules:
            b = etree.SubElement(borders, wq(side))
            b.set(wq("val"), "nil")
        elif side in preserved_tbl_vertical:
            borders.append(preserved_tbl_vertical[side])
    layout = get_or_add(tblpr, wq("tblLayout"))
    layout.set(wq("type"), "fixed")

    tbl_grid = tbl.find(wq("tblGrid"))
    if tbl_grid is None:
        tbl_grid = etree.Element(wq("tblGrid"))
        tblpr.addnext(tbl_grid)
    for gc in list(tbl_grid):
        tbl_grid.remove(gc)
    for w_dxa in widths_dxa:
        gc = etree.SubElement(tbl_grid, wq("gridCol"))
        gc.set(wq("w"), str(w_dxa))

    r_cols: set[int] = set(right_align_cols or ())
    if auto_align_numeric and right_align_cols is None and len(rows) >= 2:
        col_vals: dict[int, list[str]] = {c: [] for c in range(ncols)}
        for row in rows[1:]:
            col_cursor = 0
            for tc in row.findall(wq("tc")):
                span = _tc_grid_span(tc)
                if span == 1 and col_cursor < ncols:
                    txt = "".join(
                        t.text or ""
                        for p in tc.findall(wq("p"))
                        for t in p.findall(f".//{wq('t')}")
                    ).strip()
                    if txt and txt not in ("—", "-"):
                        col_vals[col_cursor].append(txt)
                col_cursor += span
        for col_idx, vals in col_vals.items():
            if vals and sum(1 for v in vals if _looks_numeric(v)) / len(vals) >= 0.75:
                r_cols.add(col_idx)

    row_grid_vmerge: list[dict[int, str | None]] = []
    for row in rows:
        col_map: dict[int, str | None] = {}
        col_cursor = 0
        for tc in row.findall(wq("tc")):
            span = _tc_grid_span(tc)
            vm_state = _vmerge_state(tc)
            for c in range(col_cursor, col_cursor + span):
                col_map[c] = vm_state
            col_cursor += span
        row_grid_vmerge.append(col_map)

    last_idx = len(rows) - 1
    for r_idx, row in enumerate(rows):
        trpr = get_or_add(row, wq("trPr"), insert_first=True)
        if bt.cant_split_rows and trpr.find(wq("cantSplit")) is None:
            etree.SubElement(trpr, wq("cantSplit"))
        if r_idx == 0 and bt.repeat_header_row and trpr.find(wq("tblHeader")) is None:
            etree.SubElement(trpr, wq("tblHeader"))

        tcs = row.findall(wq("tc"))
        col_cursor = 0
        for tc in tcs:
            tcpr = get_or_add(tc, wq("tcPr"), insert_first=True)
            if bt.forbid_shading or contract.monochrome:
                _strip_element(tcpr, wq("shd"))

            span = _tc_grid_span(tc)
            cell_w = sum(widths_dxa[col_cursor : col_cursor + span])
            if cell_w > 0:
                tcw = get_or_add(tcpr, wq("tcW"), insert_first=True)
                tcw.set(wq("w"), str(cell_w))
                tcw.set(wq("type"), "dxa")

            is_continued_below = r_idx + 1 < len(rows) and any(
                row_grid_vmerge[r_idx + 1].get(c) == "continue"
                for c in range(col_cursor, col_cursor + span)
            )
            if r_idx == 0:
                if len(rows) == 1:
                    bot_sz: int | None = bt.bottom_rule_eighth_pt
                elif is_continued_below:
                    bot_sz = None
                else:
                    bot_sz = bt.mid_rule_eighth_pt
                top_sz: int | None = bt.top_rule_eighth_pt
            elif r_idx == last_idx:
                top_sz = None
                bot_sz = bt.bottom_rule_eighth_pt
            else:
                top_sz = None
                bot_sz = None

            _set_cell_borders(
                tcpr,
                top_sz=top_sz,
                bot_sz=bot_sz,
                color_hex=color_hex,
                forbid_vertical_rules=bt.forbid_vertical_rules,
            )
            _set_cell_margins(tcpr, bt.cell_pad_tb_dxa, bt.cell_pad_lr_dxa)
            valign = get_or_add(tcpr, wq("vAlign"))
            valign.set(wq("val"), "center")

            font_pt = bt.header_font_pt if r_idx == 0 else bt.body_font_pt
            for p in tc.findall(wq("p")):
                ppr = get_or_add(p, wq("pPr"), insert_first=True)
                if contract.monochrome:
                    _strip_element(ppr, wq("shd"))
                set_p_spacing(ppr, before_pt=0.0, after_pt=0.0, line_multiple=1.12)
                if col_cursor in r_cols and span == 1:
                    jc_p = get_or_add(ppr, wq("jc"))
                    jc_p.set(wq("val"), "right")
                for run in p.findall(wq("r")):
                    rpr = get_or_add(run, wq("rPr"), insert_first=True)
                    if contract.monochrome:
                        _strip_element(rpr, wq("shd"))
                    set_run_props(
                        rpr,
                        contract.fonts,
                        size_pt=font_pt,
                        bold=True if r_idx == 0 else None,
                        color_hex=color_hex if contract.monochrome else None,
                    )
            col_cursor += span


def normalize_omath_element(
    omath: etree._Element,
    fonts: FontStack,
    *,
    color_hex: str = "000000",
    size_pt: float = 10.5,
    preserve_existing_color: bool = False,
) -> None:
    sz_half = pt_to_half_pt(size_pt)

    for tag in ("sSub", "sSup", "sSubSup"):
        for node in omath.findall(f".//{mq(tag)}"):
            for slot in ("e", "sub", "sup"):
                ch = node.find(mq(slot))
                if ch is not None and len(ch) == 0:
                    _fill_empty_math_slot(ch, fonts, color_hex, sz_half)

    for tag in ("f", "d", "rad", "bar", "acc", "eqArr", "mr"):
        for node in omath.findall(f".//{mq(tag)}"):
            for slot in ("e", "num", "den"):
                ch = node.find(mq(slot))
                if ch is not None and len(ch) == 0:
                    _fill_empty_math_slot(ch, fonts, color_hex, sz_half)

    for mr in omath.findall(f".//{mq('r')}"):
        wrpr = mr.find(wq("rPr"))
        if wrpr is None:
            wrpr = etree.Element(wq("rPr"))
            mrpr = mr.find(mq("rPr"))
            if mrpr is not None:
                mrpr.addnext(wrpr)
            else:
                mr.insert(0, wrpr)
        existing_col = wrpr.find(wq("color")) if preserve_existing_color else None
        keep_col = (
            existing_col is not None
            and bool(existing_col.get(wq("val")))
            and existing_col.get(wq("val"), "").lower() != "auto"
            and wq("themeColor") not in existing_col.attrib
        )
        set_run_props(
            wrpr,
            fonts,
            size_pt=size_pt,
            color_hex=None if keep_col else color_hex,
            use_math_font=True,
        )

    for ctrl in omath.findall(f".//{mq('ctrlPr')}"):
        wrpr = get_or_add(ctrl, wq("rPr"))
        existing_col = wrpr.find(wq("color")) if preserve_existing_color else None
        keep_col = (
            existing_col is not None
            and bool(existing_col.get(wq("val")))
            and existing_col.get(wq("val"), "").lower() != "auto"
            and wq("themeColor") not in existing_col.attrib
        )
        set_run_props(
            wrpr,
            fonts,
            size_pt=size_pt,
            color_hex=None if keep_col else color_hex,
            use_math_font=True,
        )


def _fill_empty_math_slot(
    slot_el: etree._Element,
    fonts: FontStack,
    color_hex: str,
    sz_half: int,
) -> None:
    mr = etree.SubElement(slot_el, mq("r"))
    mrpr = etree.SubElement(mr, mq("rPr"))
    etree.SubElement(mrpr, mq("nor"))
    wrpr = etree.SubElement(mr, wq("rPr"))
    set_rfonts(wrpr, fonts.math, fonts.east_asia)
    col = etree.SubElement(wrpr, wq("color"))
    col.set(wq("val"), color_hex.upper())
    sz = etree.SubElement(wrpr, wq("sz"))
    sz.set(wq("val"), str(sz_half))
    sz_cs = etree.SubElement(wrpr, wq("szCs"))
    sz_cs.set(wq("val"), str(sz_half))
    mt = etree.SubElement(mr, mq("t"))
    mt.set(xmlq("space"), "preserve")
    mt.text = " "


def normalize_display_math_spacing(doc_root: etree._Element) -> None:
    for omp in doc_root.findall(f".//{mq('oMathPara')}"):
        cur = omp.getparent()
        while cur is not None and cur.tag != wq("p"):
            cur = cur.getparent()
        if cur is not None:
            ppr = get_or_add(cur, wq("pPr"), insert_first=True)
            sp = get_or_add(ppr, wq("spacing"))
            sp.set(wq("line"), "240")
            sp.set(wq("lineRule"), "auto")


def sweep_monochrome_part(root: etree._Element, color_hex: str = "000000") -> None:
    for tag in (wq("shd"), wq("highlight")):
        for el in list(root.findall(f".//{tag}")):
            if _has_revision_ancestor(el):
                continue
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
    for col in root.findall(f".//{wq('color')}"):
        if _has_revision_ancestor(col):
            continue
        col.set(wq("val"), color_hex.upper())
        col.attrib.pop(wq("themeColor"), None)
        col.attrib.pop(wq("themeShade"), None)
        col.attrib.pop(wq("themeTint"), None)
    for bdr_grp in ("tblBorders", "tcBorders", "pBdr", "pgBorders"):
        for grp in root.findall(f".//{wq(bdr_grp)}"):
            if _has_revision_ancestor(grp):
                continue
            for edge in grp:
                val = edge.get(wq("val"))
                if val and val not in ("nil", "none"):
                    edge.set(wq("color"), color_hex.upper())
                    edge.attrib.pop(wq("themeColor"), None)
                    edge.attrib.pop(wq("themeShade"), None)
                    edge.attrib.pop(wq("themeTint"), None)


def _upsert_style(
    styles_root: etree._Element,
    style_id: str,
    name: str,
    style_type: str = "paragraph",
    *,
    based_on: str | None = None,
    next_style: str | None = None,
    default: bool = False,
    qformat: bool = True,
) -> etree._Element:
    target = None
    for st in styles_root.findall(wq("style")):
        if st.get(wq("styleId")) == style_id:
            target = st
            break
    if target is None:
        target = etree.SubElement(styles_root, wq("style"))
        target.set(wq("type"), style_type)
        target.set(wq("styleId"), style_id)
    if default:
        target.set(wq("default"), "1")

    nm = get_or_add(target, wq("name"), insert_first=True)
    nm.set(wq("val"), name)

    if based_on is not None:
        bo = get_or_add(target, wq("basedOn"))
        bo.set(wq("val"), based_on)
    if next_style is not None:
        nx = get_or_add(target, wq("next"))
        nx.set(wq("val"), next_style)
    if qformat and target.find(wq("qFormat")) is None:
        etree.SubElement(target, wq("qFormat"))
    return target


def _configure_heading_style(
    styles_root: etree._Element,
    style_id: str,
    name: str,
    outline_lvl: int,
    spec: HeadingSpec,
    contract: StyleContract,
) -> None:
    st = _upsert_style(styles_root, style_id, name, based_on="Normal", next_style="Normal")
    ppr = get_or_add(st, wq("pPr"))
    get_or_add(ppr, wq("keepNext"))
    get_or_add(ppr, wq("keepLines"))
    ol = get_or_add(ppr, wq("outlineLvl"))
    ol.set(wq("val"), str(outline_lvl))
    set_p_spacing(
        ppr,
        before_pt=spec.space_before_pt,
        after_pt=spec.space_after_pt,
        line_multiple=spec.line_spacing,
    )
    if spec.bottom_border_eighth_pt is not None:
        set_p_border(ppr, "bottom", spec.bottom_border_eighth_pt, contract.text_color_hex, space_pt=3)
    else:
        _strip_element(ppr, wq("pBdr"))

    heading_color = contract.text_color_hex if contract.monochrome else (spec.color_hex or contract.text_color_hex)
    rpr = get_or_add(st, wq("rPr"))
    set_run_props(
        rpr,
        contract.fonts,
        size_pt=spec.size_pt,
        bold=spec.bold,
        italic=spec.italic,
        color_hex=heading_color,
    )


def ensure_style_definitions(styles_root: etree._Element, contract: StyleContract) -> None:
    doc_defaults = get_or_add(styles_root, wq("docDefaults"), insert_first=True)
    rpr_def = get_or_add(doc_defaults, wq("rPrDefault"))
    rpr_inner = get_or_add(rpr_def, wq("rPr"))
    set_run_props(
        rpr_inner,
        contract.fonts,
        size_pt=contract.body_size_pt,
        color_hex=contract.text_color_hex,
    )
    ppr_def = get_or_add(doc_defaults, wq("pPrDefault"))
    ppr_inner = get_or_add(ppr_def, wq("pPr"))
    set_p_spacing(
        ppr_inner,
        before_pt=0.0,
        after_pt=contract.body_space_after_pt,
        line_multiple=contract.body_line_spacing,
    )

    normal = _upsert_style(styles_root, "Normal", "Normal", default=True)
    n_ppr = get_or_add(normal, wq("pPr"))
    set_p_spacing(
        n_ppr,
        before_pt=0.0,
        after_pt=contract.body_space_after_pt,
        line_multiple=contract.body_line_spacing,
    )
    n_rpr = get_or_add(normal, wq("rPr"))
    set_run_props(
        n_rpr,
        contract.fonts,
        size_pt=contract.body_size_pt,
        color_hex=contract.text_color_hex,
    )

    for body_id, body_name in (
        ("BodyText", "Body Text"),
        ("FirstParagraph", "First Paragraph"),
        ("Compact", "Compact"),
    ):
        bst = _upsert_style(styles_root, body_id, body_name, based_on="Normal")
        bppr = get_or_add(bst, wq("pPr"))
        after = 2.0 if body_id == "Compact" else contract.body_space_after_pt
        set_p_spacing(bppr, before_pt=0.0, after_pt=after, line_multiple=contract.body_line_spacing)
        brpr = get_or_add(bst, wq("rPr"))
        set_run_props(
            brpr,
            contract.fonts,
            size_pt=contract.body_size_pt,
            color_hex=contract.text_color_hex,
        )

    _configure_heading_style(styles_root, "Heading1", "heading 1", 0, contract.h1, contract)
    _configure_heading_style(styles_root, "Heading2", "heading 2", 1, contract.h2, contract)
    _configure_heading_style(styles_root, "Heading3", "heading 3", 2, contract.h3, contract)

    title_color = (
        contract.text_color_hex
        if contract.monochrome
        else (contract.h1.color_hex or contract.text_color_hex)
    )
    title_st = _upsert_style(styles_root, "Title", "Title", based_on="Normal", next_style="Subtitle")
    tppr = get_or_add(title_st, wq("pPr"))
    _strip_element(tppr, wq("outlineLvl"))
    _strip_element(tppr, wq("pBdr"))
    get_or_add(tppr, wq("jc")).set(wq("val"), "center")
    set_p_spacing(tppr, before_pt=8.0, after_pt=4.0, line_multiple=1.18)
    trpr = get_or_add(title_st, wq("rPr"))
    _strip_element(trpr, wq("spacing"))
    set_run_props(
        trpr,
        contract.fonts,
        size_pt=contract.title_size_pt,
        bold=True,
        color_hex=title_color,
    )

    sub_st = _upsert_style(styles_root, "Subtitle", "Subtitle", based_on="Normal", next_style="Normal")
    sppr = get_or_add(sub_st, wq("pPr"))
    get_or_add(sppr, wq("jc")).set(wq("val"), "center")
    set_p_spacing(sppr, before_pt=0.0, after_pt=6.0, line_multiple=1.15)
    set_run_props(
        get_or_add(sub_st, wq("rPr")),
        contract.fonts,
        size_pt=contract.subtitle_size_pt,
        italic=True,
        color_hex=contract.text_color_hex,
    )

    for meta_id, meta_name in (("MemoMeta", "MemoMeta"), ("Author", "Author"), ("Date", "Date")):
        meta_st = _upsert_style(styles_root, meta_id, meta_name, based_on="Normal")
        mppr = get_or_add(meta_st, wq("pPr"))
        _strip_element(mppr, wq("outlineLvl"))
        get_or_add(mppr, wq("jc")).set(wq("val"), "center")
        set_p_spacing(mppr, before_pt=0.0, after_pt=2.5, line_multiple=1.15)
        set_run_props(
            get_or_add(meta_st, wq("rPr")),
            contract.fonts,
            size_pt=max(contract.body_size_pt - 1.5, 8.0),
            color_hex=contract.text_color_hex,
        )

    abs_st = _upsert_style(styles_root, "Abstract", "Abstract", based_on="Normal")
    appr = get_or_add(abs_st, wq("pPr"))
    set_p_spacing(appr, before_pt=6.0, after_pt=6.0, line_multiple=1.2)
    set_p_border(appr, "top", 8, contract.text_color_hex, space_pt=4)
    set_p_border(appr, "bottom", 4, contract.text_color_hex, space_pt=4)
    set_run_props(
        get_or_add(abs_st, wq("rPr")),
        contract.fonts,
        size_pt=contract.abstract_size_pt,
        color_hex=contract.text_color_hex,
    )

    for cap_id, cap_name in (
        ("Caption", "caption"),
        ("TableCaption", "Table Caption"),
        ("ImageCaption", "Image Caption"),
    ):
        cst = _upsert_style(styles_root, cap_id, cap_name, based_on="Normal")
        cppr = get_or_add(cst, wq("pPr"))
        get_or_add(cppr, wq("jc")).set(wq("val"), "center")
        if cap_id == "ImageCaption":
            _strip_element(cppr, wq("keepNext"))
            set_p_spacing(cppr, before_pt=3.0, after_pt=10.0, line_multiple=1.15)
        else:
            get_or_add(cppr, wq("keepNext"))
            set_p_spacing(cppr, before_pt=8.0, after_pt=3.0, line_multiple=1.15)
        set_run_props(
            get_or_add(cst, wq("rPr")),
            contract.fonts,
            size_pt=contract.caption_size_pt,
            bold=True,
            color_hex=contract.text_color_hex,
        )

    note_st = _upsert_style(styles_root, "TableNote", "TableNote", based_on="Normal")
    ntppr = get_or_add(note_st, wq("pPr"))
    set_p_spacing(ntppr, before_pt=2.5, after_pt=6.0, line_multiple=1.15)
    set_run_props(
        get_or_add(note_st, wq("rPr")),
        contract.fonts,
        size_pt=contract.note_size_pt,
        color_hex=contract.text_color_hex,
    )

    bib_st = _upsert_style(styles_root, "Bibliography", "Bibliography", based_on="Normal")
    bib_ppr = get_or_add(bib_st, wq("pPr"))
    ind = get_or_add(bib_ppr, wq("ind"))
    ind.set(wq("left"), "360")
    ind.set(wq("hanging"), "360")
    set_p_spacing(bib_ppr, before_pt=0.0, after_pt=3.0, line_multiple=1.15)
    set_run_props(
        get_or_add(bib_st, wq("rPr")),
        contract.fonts,
        size_pt=max(contract.body_size_pt - 1.0, 8.5),
        color_hex=contract.text_color_hex,
    )

    code_st = _upsert_style(styles_root, "SourceCode", "Source Code", based_on="Normal")
    cp_ppr = get_or_add(code_st, wq("pPr"))
    set_p_spacing(cp_ppr, before_pt=3.0, after_pt=3.0, line_multiple=1.1)
    set_p_border(cp_ppr, "left", 6, contract.text_color_hex, space_pt=6)
    set_run_props(
        get_or_add(code_st, wq("rPr")),
        contract.fonts,
        size_pt=max(contract.body_size_pt - 1.5, 8.0),
        color_hex=contract.text_color_hex,
        use_mono_font=True,
    )

    vchar = _upsert_style(styles_root, "VerbatimChar", "Verbatim Char", style_type="character")
    set_run_props(
        get_or_add(vchar, wq("rPr")),
        contract.fonts,
        color_hex=contract.text_color_hex,
        use_mono_font=True,
    )

    for lvl in (1, 2, 3):
        toc_st = _upsert_style(styles_root, f"TOC{lvl}", f"toc {lvl}", based_on="Normal")
        tp = get_or_add(toc_st, wq("pPr"))
        ind = get_or_add(tp, wq("ind"))
        ind.set(wq("left"), str((lvl - 1) * 240))
        set_p_spacing(tp, before_pt=1.0, after_pt=1.5, line_multiple=1.15)
        set_run_props(
            get_or_add(toc_st, wq("rPr")),
            contract.fonts,
            size_pt=max(contract.body_size_pt - 0.5, 8.5),
            color_hex=contract.text_color_hex,
        )

    # Omit outlineLvl so Word's `TOC \u` field does not index its own heading.
    toc_hdr = _upsert_style(styles_root, "TOCHeading", "TOC Heading", based_on="Normal", next_style="Normal")
    th_ppr = get_or_add(toc_hdr, wq("pPr"))
    get_or_add(th_ppr, wq("keepNext"))
    get_or_add(th_ppr, wq("keepLines"))
    set_p_spacing(
        th_ppr,
        before_pt=contract.h1.space_before_pt,
        after_pt=contract.h1.space_after_pt,
        line_multiple=contract.h1.line_spacing,
    )
    if contract.h1.bottom_border_eighth_pt is not None:
        set_p_border(th_ppr, "bottom", contract.h1.bottom_border_eighth_pt, contract.text_color_hex, space_pt=3)
    set_run_props(
        get_or_add(toc_hdr, wq("rPr")),
        contract.fonts,
        size_pt=contract.h1.size_pt,
        bold=True,
        color_hex=contract.text_color_hex,
    )

    cap_fig = _upsert_style(styles_root, "CaptionedFigure", "Captioned Figure", based_on="Normal", qformat=False)
    cf_ppr = get_or_add(cap_fig, wq("pPr"))
    get_or_add(cf_ppr, wq("jc")).set(wq("val"), "center")
    get_or_add(cf_ppr, wq("keepNext"))
    set_p_spacing(cf_ppr, before_pt=6.0, after_pt=2.0, line_multiple=1.0)

    if contract.monochrome:
        sweep_monochrome_part(styles_root, contract.text_color_hex)


def apply_page_geometry(
    sect_pr: etree._Element,
    contract: StyleContract,
    *,
    preserve_orientation: bool = False,
) -> None:
    parent = sect_pr.getparent()
    if parent is not None and parent.tag == wq("sectPrChange"):
        return

    pg = contract.page
    w_dxa = cm_to_dxa(pg.width_cm)
    h_dxa = cm_to_dxa(pg.height_cm)

    existing_pg_sz = sect_pr.find(wq("pgSz"))
    is_landscape = False
    if preserve_orientation and existing_pg_sz is not None:
        orient = (existing_pg_sz.get(wq("orient")) or "").lower()
        if orient == "landscape":
            is_landscape = True
        else:
            try:
                cur_w = int(existing_pg_sz.get(wq("w")) or 0)
                cur_h = int(existing_pg_sz.get(wq("h")) or 0)
                if cur_w > cur_h > 0:
                    is_landscape = True
            except ValueError:
                pass

    pg_sz = get_or_add(sect_pr, wq("pgSz"))
    if is_landscape:
        pg_sz.set(wq("w"), str(max(w_dxa, h_dxa)))
        pg_sz.set(wq("h"), str(min(w_dxa, h_dxa)))
        pg_sz.set(wq("orient"), "landscape")
    else:
        pg_sz.set(wq("w"), str(min(w_dxa, h_dxa)) if preserve_orientation else str(w_dxa))
        pg_sz.set(wq("h"), str(max(w_dxa, h_dxa)) if preserve_orientation else str(h_dxa))
        if (pg_sz.get(wq("orient")) or "").lower() == "landscape":
            pg_sz.attrib.pop(wq("orient"), None)

    pg_mar = get_or_add(sect_pr, wq("pgMar"))
    pg_mar.set(wq("top"), str(cm_to_dxa(pg.top_margin_cm)))
    pg_mar.set(wq("bottom"), str(cm_to_dxa(pg.bottom_margin_cm)))
    pg_mar.set(wq("left"), str(cm_to_dxa(pg.left_margin_cm)))
    pg_mar.set(wq("right"), str(cm_to_dxa(pg.right_margin_cm)))
    pg_mar.set(wq("header"), str(cm_to_dxa(pg.header_distance_cm)))
    pg_mar.set(wq("footer"), str(cm_to_dxa(pg.footer_distance_cm)))
    pg_mar.set(wq("gutter"), "0")

    if pg.different_first_page:
        get_or_add(sect_pr, wq("titlePg"))
    else:
        _strip_element(sect_pr, wq("titlePg"))
