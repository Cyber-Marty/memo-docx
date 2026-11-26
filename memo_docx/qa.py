"""Declarative Schematron-style OOXML conformance validator for memo-docx."""

from __future__ import annotations

import posixpath
import re
import urllib.parse
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

from lxml import etree

from memo_docx.models import QaFinding, QaReport, QaSeverity, StyleContract, pt_to_half_pt
from memo_docx.ooxml import PKG_REL_NS, is_equation_layout_table, mq, parse_xml_bytes, wq

ACTIVE_STYLE_PART_RE = re.compile(r"^word/(document|styles|header\d*|footer\d*)\.xml$")
CONTENT_XML_PART_RE = re.compile(r"^word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$")
HEADER_FOOTER_OR_DOC_RE = re.compile(r"^word/(document|header\d*|footer\d*)\.xml$")
HEADING_STYLE_ID_RE = re.compile(r"^Heading([1-9])$", re.IGNORECASE)
HEADING_STYLE_NAME_RE = re.compile(r"^heading\s+([1-9])$", re.IGNORECASE)

BODY_STYLE_IDS = frozenset({"Normal", "BodyText", "FirstParagraph", "Compact"})
CODE_PARA_STYLES = frozenset({"SourceCode", "Code", "CodeBlock", "Preformatted"})
SEMANTIC_RUN_STYLES = frozenset(
    {
        "VerbatimChar",
        "SourceCode",
        "CodeChar",
        "InlineCode",
        "Hyperlink",
        "FootnoteReference",
        "EndnoteReference",
        "FootnoteCharacters",
        "PageNumber",
    }
)
OMML_CONTAINER_SLOTS: dict[str, tuple[str, ...]] = {
    "sSub": ("e", "sub"),
    "sSup": ("e", "sup"),
    "sSubSup": ("e", "sub", "sup"),
    "f": ("num", "den"),
    "d": ("e",),
    "rad": ("e",),
    "bar": ("e",),
    "acc": ("e",),
    "eqArr": ("e",),
    "mr": ("e",),
}
OMML_CHECK_SLOTS = ("e", "sub", "sup", "num", "den")

BOLD_MD_RE = re.compile(r"(?<!\*)\*\*(?!\s|\*)[^*\n]+?(?<!\s)\*\*(?!\*)")
DISPLAY_MATH_MD_RE = re.compile(r"\$\$")
INLINE_MATH_CANDIDATE_RE = re.compile(r"(?<!\$)\$(?!\$|\s)([^$\n]{1,120}?)(?<!\s)\$(?!\$|\d)")
LATEX_CMD_RE = re.compile(r"\\[A-Za-z]+")
MATH_SUB_SUP_RE = re.compile(r"[_^{}]")
MATH_REL_OP_RE = re.compile(r"[=<>±×÷∑∫≈≠≤≥]|(?:\s[+\-*/]\s)|[A-Za-z]\s*[+\-*/=<>]\s*[A-Za-z0-9]")
MATH_SINGLE_VAR_OR_FN_RE = re.compile(r"^(?:[A-Za-z]|[A-Za-z]\([A-Za-z0-9, ]+\))$")

FIELD_ERROR_STRINGS = (
    "Error! Reference source not found",
    "Error! Bookmark not defined",
    "Error! Not a valid bookmark self-reference",
    "错误!未找到引用源",
    "错误! 未找到引用源",
)

TABLE_WIDTH_TOLERANCE_DXA = 25
MIN_BODY_PARAS_FOR_HEADING_WARNING = 8


@dataclass(frozen=True)
class QaContext:
    """Immutable snapshot of an unpacked .docx (and optional baseline) for pure rule checks."""

    docx_path: Path
    contract: StyleContract
    zip_names: frozenset[str]
    parsed_xml: dict[str, etree._Element]
    xml_parse_errors: dict[str, str]
    original_docx: Path | None = None
    original_zip_names: frozenset[str] | None = None
    original_parsed_xml: dict[str, etree._Element] | None = None
    stats: dict[str, int | float] = field(default_factory=dict)

    @property
    def document_root(self) -> etree._Element | None:
        return self.parsed_xml.get("word/document.xml")

    @property
    def styles_root(self) -> etree._Element | None:
        return self.parsed_xml.get("word/styles.xml")

    @property
    def settings_root(self) -> etree._Element | None:
        return self.parsed_xml.get("word/settings.xml")


@dataclass(frozen=True)
class QaRule:
    rule_id: str
    description: str
    check: Callable[[QaContext], list[QaFinding]]


def _is_xml_entry(name: str) -> bool:
    lower = name.lower()
    return lower.endswith(".xml") or lower.endswith(".rels")


def _load_opc_archive(
    docx_path: Path,
) -> tuple[frozenset[str], dict[str, etree._Element], dict[str, str]]:
    parsed: dict[str, etree._Element] = {}
    errors: dict[str, str] = {}
    with zipfile.ZipFile(docx_path, "r") as zf:
        names = frozenset(info.filename for info in zf.infolist() if not info.is_dir())
        for name in sorted(names):
            if not _is_xml_entry(name):
                continue
            try:
                parsed[name] = parse_xml_bytes(zf.read(name))
            except etree.XMLSyntaxError as exc:
                errors[name] = str(exc)
    return names, parsed, errors


def _get_p_style(p: etree._Element) -> str | None:
    ppr = p.find(wq("pPr"))
    if ppr is None:
        return None
    pst = ppr.find(wq("pStyle"))
    return pst.get(wq("val")) if pst is not None else None


def _get_r_style(r: etree._Element) -> str | None:
    rpr = r.find(wq("rPr"))
    if rpr is None:
        return None
    rst = rpr.find(wq("rStyle"))
    return rst.get(wq("val")) if rst is not None else None


def _paragraph_text(p: etree._Element) -> str:
    return "".join(t.text or "" for t in p.findall(f".//{wq('t')}")).strip()


def _is_inside_table(el: etree._Element) -> bool:
    parent = el.getparent()
    while parent is not None:
        if parent.tag == wq("tbl"):
            return True
        parent = parent.getparent()
    return False


def _top_level_tables(doc_root: etree._Element) -> list[etree._Element]:
    body = doc_root.find(wq("body"))
    if body is None:
        return []
    return [tbl for tbl in body.findall(f".//{wq('tbl')}") if not _is_inside_table(tbl)]


def _body_non_table_paragraphs(doc_root: etree._Element) -> list[etree._Element]:
    body = doc_root.find(wq("body"))
    if body is None:
        return []
    return [p for p in body.findall(f".//{wq('p')}") if not _is_inside_table(p)]


def _build_style_map(styles_root: etree._Element | None) -> dict[str, etree._Element]:
    if styles_root is None:
        return {}
    result: dict[str, etree._Element] = {}
    for st in styles_root.findall(wq("style")):
        sid = st.get(wq("styleId"))
        if sid:
            result[sid] = st
    return result


def _style_has_outline_lvl(
    style_id: str, style_map: dict[str, etree._Element]
) -> bool:
    visited: set[str] = set()
    cur: str | None = style_id
    while cur and cur not in visited:
        visited.add(cur)
        st = style_map.get(cur)
        if st is None:
            return False
        ppr = st.find(wq("pPr"))
        if ppr is not None and ppr.find(wq("outlineLvl")) is not None:
            return True
        based = st.find(wq("basedOn"))
        cur = based.get(wq("val")) if based is not None else None
    return False


def _is_heading_style_id(style_id: str, style_map: dict[str, etree._Element]) -> bool:
    if HEADING_STYLE_ID_RE.match(style_id):
        return True
    st = style_map.get(style_id)
    if st is not None:
        nm = st.find(wq("name"))
        if nm is not None and HEADING_STYLE_NAME_RE.match(nm.get(wq("val")) or ""):
            return True
    return False


def _is_bold_flag(rpr: etree._Element | None) -> bool | None:
    if rpr is None:
        return None
    b = rpr.find(wq("b"))
    if b is None:
        return None
    val = b.get(wq("val"))
    if val is None:
        return True
    return val.lower() not in ("0", "false", "off")


def _extract_sz_half(rpr: etree._Element | None) -> int | None:
    if rpr is None:
        return None
    sz = rpr.find(wq("sz"))
    if sz is None:
        return None
    raw = sz.get(wq("val"))
    if raw is None:
        return None
    try:
        return int(raw)
    except ValueError:
        return None


def _is_active_border(edge: etree._Element | None) -> bool:
    if edge is None:
        return False
    val = edge.get(wq("val"))
    return bool(val and val.lower() not in ("nil", "none"))


def _border_sz_eighth(edge: etree._Element | None) -> int | None:
    if edge is None or not _is_active_border(edge):
        return None
    raw = edge.get(wq("sz"))
    if raw is None:
        return None
    try:
        return int(raw)
    except ValueError:
        return None


def _is_math_like_inline_span(inner: str) -> bool:
    if LATEX_CMD_RE.search(inner):
        return True
    if MATH_SUB_SUP_RE.search(inner):
        return True
    if MATH_REL_OP_RE.search(inner):
        return True
    if MATH_SINGLE_VAR_OR_FN_RE.match(inner):
        return True
    return False


def _extract_non_code_paragraph_text(p: etree._Element) -> str:
    """Concatenate non-code w:t text in a paragraph, inserting a null sentinel around skipped runs."""
    chunks: list[str] = []
    for child in p:
        if child.tag == wq("r"):
            rstyle = _get_r_style(child)
            if rstyle in SEMANTIC_RUN_STYLES:
                chunks.append("\x00")
                continue
            for t in child.findall(wq("t")):
                if t.text:
                    chunks.append(t.text)
        elif child.tag == wq("hyperlink"):
            for r in child.findall(wq("r")):
                rstyle = _get_r_style(r)
                if rstyle in SEMANTIC_RUN_STYLES:
                    chunks.append("\x00")
                    continue
                for t in r.findall(wq("t")):
                    if t.text:
                        chunks.append(t.text)
        elif child.tag in (mq("oMath"), mq("oMathPara")):
            chunks.append("\x00")
    return "".join(chunks)


def _measure_direct_formatting(ctx: QaContext) -> tuple[int, int, float]:
    doc_root = ctx.document_root
    if doc_root is None:
        return 0, 0, 0.0

    total = 0
    with_direct = 0
    for p in _body_non_table_paragraphs(doc_root):
        pstyle = _get_p_style(p)
        if pstyle in CODE_PARA_STYLES or (pstyle and pstyle.upper().startswith("TOC")):
            continue

        direct_runs = list(p.findall(wq("r")))
        if not direct_runs:
            continue

        in_field = False
        has_visible_text = False
        has_direct_override = False
        for r in direct_runs:
            for fc in r.findall(wq("fldChar")):
                ftype = fc.get(wq("fldCharType"))
                if ftype == "begin":
                    in_field = True
                elif ftype == "end":
                    in_field = False

            run_text = "".join(t.text or "" for t in r.findall(wq("t"))).strip()
            if not run_text:
                continue
            has_visible_text = True

            if in_field:
                continue
            if _get_r_style(r) in SEMANTIC_RUN_STYLES:
                continue

            rpr = r.find(wq("rPr"))
            if rpr is not None and (
                rpr.find(wq("rFonts")) is not None
                or rpr.find(wq("sz")) is not None
                or rpr.find(wq("color")) is not None
            ):
                has_direct_override = True

        if has_visible_text:
            total += 1
            if has_direct_override:
                with_direct += 1

    ratio = round(with_direct / total, 4) if total > 0 else 0.0
    return with_direct, total, ratio


def _check_opc_xml_wellformed(ctx: QaContext) -> list[QaFinding]:
    return [
        QaFinding(
            rule_id="OPC_XML_WELLFORMED",
            severity=QaSeverity.ERROR,
            message=f"Malformed XML in {entry}: {err}",
            location=entry,
            count=1,
        )
        for entry, err in sorted(ctx.xml_parse_errors.items())
    ]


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


def _check_opc_rels_integrity(ctx: QaContext) -> list[QaFinding]:
    findings: list[QaFinding] = []
    rel_tag = f"{{{PKG_REL_NS}}}Relationship"
    for entry, root in sorted(ctx.parsed_xml.items()):
        if not entry.lower().endswith(".rels"):
            continue
        missing: list[str] = []
        for rel in root.findall(rel_tag):
            if (rel.get("TargetMode") or "").lower() == "external":
                continue
            target = rel.get("Target") or ""
            resolved = _resolve_rel_target(entry, target)
            if resolved is None:
                continue
            unquoted = urllib.parse.unquote(resolved)
            if (
                resolved.startswith("..")
                or (resolved not in ctx.zip_names and unquoted not in ctx.zip_names)
            ):
                missing.append(f"{rel.get('Id', '?')}->{target} ({resolved})")
        if missing:
            findings.append(
                QaFinding(
                    rule_id="OPC_RELS_INTEGRITY",
                    severity=QaSeverity.ERROR,
                    message=f"Broken internal OPC relationship target(s): {', '.join(missing[:5])}",
                    location=entry,
                    count=len(missing),
                )
            )
    return findings


def _check_style_real_headings(ctx: QaContext) -> list[QaFinding]:
    doc_root = ctx.document_root
    if doc_root is None:
        return []

    findings: list[QaFinding] = []
    style_map = _build_style_map(ctx.styles_root)
    body_sz_half = pt_to_half_pt(ctx.contract.body_size_pt)

    used_heading_styles: set[str] = set()
    real_heading_count = 0
    body_para_count = 0
    pseudo_headings: list[str] = []

    for p in _body_non_table_paragraphs(doc_root):
        text = _paragraph_text(p)
        pstyle = _get_p_style(p)

        if pstyle and (_is_heading_style_id(pstyle, style_map) or _style_has_outline_lvl(pstyle, style_map)):
            real_heading_count += 1
            if _is_heading_style_id(pstyle, style_map):
                used_heading_styles.add(pstyle)
            continue

        if not text:
            continue

        if pstyle in (None, *BODY_STYLE_IDS):
            body_para_count += 1

            if (
                len(text) <= 120
                and p.find(f".//{mq('oMath')}") is None
                and p.find(f".//{mq('oMathPara')}") is None
                and p.find(f".//{wq('drawing')}") is None
                and p.find(f".//{wq('pict')}") is None
            ):
                ppr = p.find(wq("pPr"))
                p_rpr = ppr.find(wq("rPr")) if ppr is not None else None
                p_bold = _is_bold_flag(p_rpr)
                p_sz = _extract_sz_half(p_rpr)

                total_chars = 0
                bold_chars = 0
                max_sz: int | None = None
                for r in p.findall(wq("r")):
                    r_txt = "".join(t.text or "" for t in r.findall(wq("t"))).strip()
                    if not r_txt:
                        continue
                    rpr = r.find(wq("rPr"))
                    r_bold = _is_bold_flag(rpr)
                    eff_bold = r_bold if r_bold is not None else bool(p_bold)
                    r_sz = _extract_sz_half(rpr)
                    eff_sz = r_sz if r_sz is not None else p_sz

                    n_chars = len(r_txt)
                    total_chars += n_chars
                    if eff_bold:
                        bold_chars += n_chars
                    if eff_sz is not None:
                        max_sz = eff_sz if max_sz is None else max(max_sz, eff_sz)

                if (
                    total_chars > 0
                    and (bold_chars / total_chars) >= 0.9
                    and max_sz is not None
                    and max_sz > body_sz_half
                ):
                    pseudo_headings.append(text[:60])

    missing_outline = sorted(
        sid for sid in used_heading_styles if not _style_has_outline_lvl(sid, style_map)
    )
    if missing_outline:
        findings.append(
            QaFinding(
                rule_id="STYLE_REAL_HEADINGS",
                severity=QaSeverity.ERROR,
                message=(
                    f"Used heading style(s) missing w:outlineLvl in styles.xml: "
                    f"{', '.join(missing_outline)}"
                ),
                location="word/styles.xml",
                count=len(missing_outline),
            )
        )

    if pseudo_headings:
        findings.append(
            QaFinding(
                rule_id="STYLE_REAL_HEADINGS",
                severity=QaSeverity.ERROR,
                message=(
                    f"Detected {len(pseudo_headings)} bold oversized Normal/unstyled pseudo-heading(s), "
                    f"e.g. {pseudo_headings[0]!r}"
                ),
                location="word/document.xml",
                count=len(pseudo_headings),
            )
        )

    if body_para_count >= MIN_BODY_PARAS_FOR_HEADING_WARNING and real_heading_count == 0:
        findings.append(
            QaFinding(
                rule_id="STYLE_REAL_HEADINGS",
                severity=QaSeverity.WARNING,
                message=(
                    f"Document has {body_para_count} body paragraphs but 0 real Heading paragraphs."
                ),
                location="word/document.xml",
                count=1,
            )
        )

    return findings


def _check_style_direct_fmt_ratio(ctx: QaContext) -> list[QaFinding]:
    with_direct, total, ratio = _measure_direct_formatting(ctx)
    if total == 0:
        return []
    if ratio > ctx.contract.max_direct_rpr_ratio:
        return [
            QaFinding(
                rule_id="STYLE_DIRECT_FMT_RATIO",
                severity=QaSeverity.ERROR,
                message=(
                    f"Direct run font/size/color override ratio {ratio:.2%} ({with_direct}/{total} "
                    f"body paragraphs) exceeds limit {ctx.contract.max_direct_rpr_ratio:.2%}."
                ),
                location="word/document.xml",
                count=with_direct,
            )
        ]
    return []


_REVISION_HISTORY_TAGS = frozenset(
    {
        wq("rPrChange"),
        wq("pPrChange"),
        wq("tblPrChange"),
        wq("tcPrChange"),
        wq("sectPrChange"),
        wq("del"),
    }
)


def _preexisting_ins_ids(ctx: QaContext) -> frozenset[str]:
    if ctx.original_parsed_xml is None:
        return frozenset()
    orig_doc = ctx.original_parsed_xml.get("word/document.xml")
    if orig_doc is None:
        return frozenset()
    return frozenset(
        ins_id
        for ins in orig_doc.findall(f".//{wq('ins')}")
        if (ins_id := ins.get(wq("id"))) is not None
    )


def _in_historical_or_preserved_revision(
    el: etree._Element,
    preexisting_ins: frozenset[str],
) -> bool:
    cur = el.getparent()
    while cur is not None:
        if cur.tag in _REVISION_HISTORY_TAGS:
            return True
        if cur.tag == wq("ins") and cur.get(wq("id")) in preexisting_ins:
            return True
        cur = cur.getparent()
    return False


def _check_monochrome_zero_shd(ctx: QaContext) -> list[QaFinding]:
    if not ctx.contract.monochrome:
        return []
    preexisting_ins = _preexisting_ins_ids(ctx)
    findings: list[QaFinding] = []
    for entry, root in sorted(ctx.parsed_xml.items()):
        if not ACTIVE_STYLE_PART_RE.match(entry):
            continue
        shds = [
            el
            for el in root.findall(f".//{wq('shd')}")
            if not _in_historical_or_preserved_revision(el, preexisting_ins)
        ]
        if shds:
            findings.append(
                QaFinding(
                    rule_id="MONOCHROME_ZERO_SHD",
                    severity=QaSeverity.ERROR,
                    message=f"Found {len(shds)} <w:shd> shading element(s) under monochrome contract.",
                    location=entry,
                    count=len(shds),
                )
            )
    return findings


def _check_monochrome_all_black(ctx: QaContext) -> list[QaFinding]:
    if not ctx.contract.monochrome:
        return []
    expected = ctx.contract.text_color_hex.upper()
    preexisting_ins = _preexisting_ins_ids(ctx)
    findings: list[QaFinding] = []

    for entry, root in sorted(ctx.parsed_xml.items()):
        if not ACTIVE_STYLE_PART_RE.match(entry):
            continue
        bad_colors: list[str] = []

        for col in root.findall(f".//{wq('color')}"):
            if _in_historical_or_preserved_revision(col, preexisting_ins):
                continue
            val = col.get(wq("val"))
            theme = col.get(wq("themeColor"))
            if theme is not None:
                bad_colors.append(f"w:color(themeColor={theme})")
            elif val is not None and val.lower() != "auto" and val.upper() != expected:
                bad_colors.append(f"w:color({val})")

        for grp_name in ("tblBorders", "tcBorders", "pBdr", "pgBorders"):
            for grp in root.findall(f".//{wq(grp_name)}"):
                if _in_historical_or_preserved_revision(grp, preexisting_ins):
                    continue
                for edge in grp:
                    if not _is_active_border(edge):
                        continue
                    theme = edge.get(wq("themeColor"))
                    color = edge.get(wq("color"))
                    if theme is not None:
                        bad_colors.append(f"{grp_name}(themeColor={theme})")
                    elif color is not None and color.lower() != "auto" and color.upper() != expected:
                        bad_colors.append(f"{grp_name}({color})")

        if bad_colors:
            sample = ", ".join(sorted(set(bad_colors))[:5])
            findings.append(
                QaFinding(
                    rule_id="MONOCHROME_ALL_BLACK",
                    severity=QaSeverity.ERROR,
                    message=(
                        f"Found {len(bad_colors)} non-{expected} color value(s): {sample}"
                    ),
                    location=entry,
                    count=len(bad_colors),
                )
            )
    return findings


def _check_omml_zero_empty_nodes(ctx: QaContext) -> list[QaFinding]:
    findings: list[QaFinding] = []
    for entry, root in sorted(ctx.parsed_xml.items()):
        if not CONTENT_XML_PART_RE.match(entry):
            continue
        empty_hits: list[str] = []
        for container_tag in OMML_CONTAINER_SLOTS:
            for node in root.findall(f".//{mq(container_tag)}"):
                for slot in OMML_CHECK_SLOTS:
                    for ch in node.findall(mq(slot)):
                        if len(ch) == 0 and not (ch.text or "").strip():
                            empty_hits.append(f"m:{container_tag}/m:{slot}")
        if empty_hits:
            findings.append(
                QaFinding(
                    rule_id="OMML_ZERO_EMPTY_NODES",
                    severity=QaSeverity.ERROR,
                    message=(
                        f"Found {len(empty_hits)} empty OMML slot(s): "
                        f"{', '.join(empty_hits[:5])}"
                    ),
                    location=entry,
                    count=len(empty_hits),
                )
            )
    return findings


def _check_omml_zero_raw_backslash(ctx: QaContext) -> list[QaFinding]:
    findings: list[QaFinding] = []
    for entry, root in sorted(ctx.parsed_xml.items()):
        if not CONTENT_XML_PART_RE.match(entry):
            continue
        bad_texts = [
            mt.text for mt in root.findall(f".//{mq('t')}") if mt.text and "\\" in mt.text
        ]
        if bad_texts:
            findings.append(
                QaFinding(
                    rule_id="OMML_ZERO_RAW_BACKSLASH",
                    severity=QaSeverity.ERROR,
                    message=(
                        f"Found {len(bad_texts)} OMML <m:t> node(s) containing raw backslash, "
                        f"e.g. {bad_texts[0]!r}"
                    ),
                    location=entry,
                    count=len(bad_texts),
                )
            )
    return findings


def _check_text_zero_stray_markdown(ctx: QaContext) -> list[QaFinding]:
    findings: list[QaFinding] = []
    for entry, root in sorted(ctx.parsed_xml.items()):
        if not CONTENT_XML_PART_RE.match(entry):
            continue
        hits: list[str] = []
        for p in root.findall(f".//{wq('p')}"):
            if _get_p_style(p) in CODE_PARA_STYLES:
                continue
            text = _extract_non_code_paragraph_text(p)
            if not text:
                continue
            for segment in text.split("\x00"):
                if not segment:
                    continue
                for m in BOLD_MD_RE.finditer(segment):
                    hits.append(m.group(0)[:40])
                for m in DISPLAY_MATH_MD_RE.finditer(segment):
                    hits.append("$$")
                for m in INLINE_MATH_CANDIDATE_RE.finditer(segment):
                    if _is_math_like_inline_span(m.group(1)):
                        hits.append(m.group(0)[:40])
        if hits:
            findings.append(
                QaFinding(
                    rule_id="TEXT_ZERO_STRAY_MARKDOWN",
                    severity=QaSeverity.ERROR,
                    message=(
                        f"Found {len(hits)} unparsed Markdown/LaTeX token(s) in text runs, "
                        f"e.g. {hits[0]!r}"
                    ),
                    location=entry,
                    count=len(hits),
                )
            )
    return findings


def _check_omml_display_spacing(ctx: QaContext) -> list[QaFinding]:
    doc_root = ctx.document_root
    if doc_root is None:
        return []
    bad_count = 0
    for omp in doc_root.findall(f".//{mq('oMathPara')}"):
        parent = omp.getparent()
        if parent is None or parent.tag != wq("p"):
            continue
        ppr = parent.find(wq("pPr"))
        sp = ppr.find(wq("spacing")) if ppr is not None else None
        line_val = sp.get(wq("line")) if sp is not None else None
        if line_val != "240":
            bad_count += 1
    if bad_count:
        return [
            QaFinding(
                rule_id="OMML_DISPLAY_SPACING",
                severity=QaSeverity.ERROR,
                message=(
                    f"{bad_count} display equation paragraph(s) lack w:spacing/@w:line=\"240\"."
                ),
                location="word/document.xml",
                count=bad_count,
            )
        ]
    return []


def _check_booktabs_rules(ctx: QaContext) -> list[QaFinding]:
    doc_root = ctx.document_root
    if doc_root is None:
        return []

    bt = ctx.contract.booktabs
    findings: list[QaFinding] = []

    for tbl_idx, tbl in enumerate(_top_level_tables(doc_root)):
        if is_equation_layout_table(tbl):
            continue
        rows = tbl.findall(wq("tr"))
        if len(rows) < 2:
            continue

        issues: list[str] = []
        tblpr = tbl.find(wq("tblPr"))
        tbl_bdrs = tblpr.find(wq("tblBorders")) if tblpr is not None else None

        if bt.forbid_vertical_rules:
            if tbl_bdrs is not None:
                for side in ("left", "right", "insideV"):
                    if _is_active_border(tbl_bdrs.find(wq(side))):
                        issues.append(f"tblBorders/{side} is non-nil")
            cell_v_hits = 0
            for row in rows:
                for tc in row.findall(wq("tc")):
                    tcpr = tc.find(wq("tcPr"))
                    tcb = tcpr.find(wq("tcBorders")) if tcpr is not None else None
                    if tcb is None:
                        continue
                    for side in ("left", "right"):
                        if _is_active_border(tcb.find(wq(side))):
                            cell_v_hits += 1
            if cell_v_hits:
                issues.append(f"{cell_v_hits} cell vertical border(s) are non-nil")

        if bt.repeat_header_row:
            trpr0 = rows[0].find(wq("trPr"))
            if trpr0 is None or trpr0.find(wq("tblHeader")) is None:
                issues.append("row 0 missing w:tblHeader")

        if bt.cant_split_rows:
            missing_cs = sum(
                1
                for row in rows
                if row.find(wq("trPr")) is None or row.find(wq("trPr")).find(wq("cantSplit")) is None
            )
            if missing_cs:
                issues.append(f"{missing_cs} row(s) missing w:cantSplit")

        tbl_top_sz = _border_sz_eighth(tbl_bdrs.find(wq("top")) if tbl_bdrs is not None else None)
        tbl_bot_sz = _border_sz_eighth(tbl_bdrs.find(wq("bottom")) if tbl_bdrs is not None else None)

        row0_cells = rows[0].findall(wq("tc"))
        row1_cells = rows[1].findall(wq("tc"))
        last_cells = rows[-1].findall(wq("tc"))

        def _cell_edge_sz(tc: etree._Element, side: str) -> int | None:
            tcpr = tc.find(wq("tcPr"))
            tcb = tcpr.find(wq("tcBorders")) if tcpr is not None else None
            return _border_sz_eighth(tcb.find(wq(side)) if tcb is not None else None)

        bad_top = 0
        bad_mid = 0
        for idx, tc in enumerate(row0_cells):
            eff_top = _cell_edge_sz(tc, "top")
            if eff_top is None:
                eff_top = tbl_top_sz
            if eff_top != bt.top_rule_eighth_pt:
                bad_top += 1

            eff_mid = _cell_edge_sz(tc, "bottom")
            if eff_mid is None and idx < len(row1_cells):
                eff_mid = _cell_edge_sz(row1_cells[idx], "top")
            if eff_mid != bt.mid_rule_eighth_pt:
                bad_mid += 1

        if bad_top:
            issues.append(f"top rule != {bt.top_rule_eighth_pt} (1/8pt) on {bad_top} header cell(s)")
        if bad_mid:
            issues.append(f"header mid rule != {bt.mid_rule_eighth_pt} (1/8pt) on {bad_mid} cell(s)")

        bad_bot = 0
        for tc in last_cells:
            eff_bot = _cell_edge_sz(tc, "bottom")
            if eff_bot is None:
                eff_bot = tbl_bot_sz
            if eff_bot != bt.bottom_rule_eighth_pt:
                bad_bot += 1
        if bad_bot:
            issues.append(
                f"bottom rule != {bt.bottom_rule_eighth_pt} (1/8pt) on {bad_bot} last-row cell(s)"
            )

        if issues:
            findings.append(
                QaFinding(
                    rule_id="BOOKTABS_RULES",
                    severity=QaSeverity.ERROR,
                    message=f"Table {tbl_idx} violates Booktabs rules: {'; '.join(issues)}",
                    location=f"word/document.xml:tbl[{tbl_idx}]",
                    count=len(issues),
                )
            )
    return findings


def _check_booktabs_width_exact(ctx: QaContext) -> list[QaFinding]:
    doc_root = ctx.document_root
    if doc_root is None:
        return []
    target_dxa = ctx.contract.page.content_width_dxa
    findings: list[QaFinding] = []

    for tbl_idx, tbl in enumerate(_top_level_tables(doc_root)):
        tbl_grid = tbl.find(wq("tblGrid"))
        if tbl_grid is None:
            grid_sum = 0
        else:
            grid_sum = 0
            for gc in tbl_grid.findall(wq("gridCol")):
                try:
                    grid_sum += int(gc.get(wq("w")) or 0)
                except ValueError:
                    grid_sum += 0
        if abs(grid_sum - target_dxa) > TABLE_WIDTH_TOLERANCE_DXA:
            findings.append(
                QaFinding(
                    rule_id="BOOKTABS_WIDTH_EXACT",
                    severity=QaSeverity.ERROR,
                    message=(
                        f"Table {tbl_idx} tblGrid width {grid_sum} dxa differs from "
                        f"content width {target_dxa} dxa by {abs(grid_sum - target_dxa)} dxa "
                        f"(limit ±{TABLE_WIDTH_TOLERANCE_DXA} dxa)."
                    ),
                    location=f"word/document.xml:tbl[{tbl_idx}]",
                    count=1,
                )
            )
    return findings


def _check_fields_update_on_open(ctx: QaContext) -> list[QaFinding]:
    field_count = 0
    for entry, root in ctx.parsed_xml.items():
        if not HEADER_FOOTER_OR_DOC_RE.match(entry):
            continue
        field_count += len(root.findall(f".//{wq('fldChar')}"))
        field_count += len(root.findall(f".//{wq('fldSimple')}"))

    if field_count == 0:
        return []

    settings = ctx.settings_root
    upd = settings.find(wq("updateFields")) if settings is not None else None
    val = upd.get(wq("val")) if upd is not None else None
    enabled = upd is not None and (val is None or val.lower() in ("true", "1", "on"))
    if not enabled:
        return [
            QaFinding(
                rule_id="FIELDS_UPDATE_ON_OPEN",
                severity=QaSeverity.ERROR,
                message=(
                    f"Document contains {field_count} field node(s) but word/settings.xml "
                    f"lacks <w:updateFields w:val=\"true\"/>."
                ),
                location="word/settings.xml",
                count=1,
            )
        ]
    return []


def _check_fields_no_error_strings(ctx: QaContext) -> list[QaFinding]:
    findings: list[QaFinding] = []
    for entry, root in sorted(ctx.parsed_xml.items()):
        if not CONTENT_XML_PART_RE.match(entry):
            continue
        hits: list[str] = []
        for p in root.findall(f".//{wq('p')}"):
            text = _paragraph_text(p)
            if not text:
                continue
            for pat in FIELD_ERROR_STRINGS:
                if pat in text:
                    hits.append(pat)
        if hits:
            findings.append(
                QaFinding(
                    rule_id="FIELDS_NO_ERROR_STRINGS",
                    severity=QaSeverity.ERROR,
                    message=f"Found {len(hits)} Word field error string(s): {hits[0]!r}",
                    location=entry,
                    count=len(hits),
                )
            )
    return findings


def _count_tracked_changes(parsed_xml: dict[str, etree._Element]) -> tuple[int, int]:
    ins_total = 0
    del_total = 0
    for entry, root in parsed_xml.items():
        if not CONTENT_XML_PART_RE.match(entry):
            continue
        ins_total += len(root.findall(f".//{wq('ins')}"))
        del_total += len(root.findall(f".//{wq('del')}"))
    return ins_total, del_total


def _check_lossless_preservation(ctx: QaContext) -> list[QaFinding]:
    if ctx.original_docx is None or ctx.original_zip_names is None or ctx.original_parsed_xml is None:
        return []

    findings: list[QaFinding] = []

    if "word/comments.xml" in ctx.original_zip_names:
        orig_comments_root = ctx.original_parsed_xml.get("word/comments.xml")
        orig_count = (
            len(orig_comments_root.findall(f".//{wq('comment')}"))
            if orig_comments_root is not None
            else 0
        )
        if "word/comments.xml" not in ctx.zip_names:
            findings.append(
                QaFinding(
                    rule_id="LOSSLESS_PRESERVATION",
                    severity=QaSeverity.ERROR,
                    message=f"Original word/comments.xml ({orig_count} comment(s)) was dropped.",
                    location="word/comments.xml",
                    count=max(orig_count, 1),
                )
            )
        else:
            cur_comments_root = ctx.parsed_xml.get("word/comments.xml")
            cur_count = (
                len(cur_comments_root.findall(f".//{wq('comment')}"))
                if cur_comments_root is not None
                else 0
            )
            if cur_count < orig_count:
                findings.append(
                    QaFinding(
                        rule_id="LOSSLESS_PRESERVATION",
                        severity=QaSeverity.ERROR,
                        message=(
                            f"Comment count dropped from {orig_count} to {cur_count} in word/comments.xml."
                        ),
                        location="word/comments.xml",
                        count=orig_count - cur_count,
                    )
                )

    orig_media = {n for n in ctx.original_zip_names if n.startswith("word/media/")}
    cur_media = {n for n in ctx.zip_names if n.startswith("word/media/")}
    missing_media = sorted(orig_media - cur_media)
    if missing_media:
        findings.append(
            QaFinding(
                rule_id="LOSSLESS_PRESERVATION",
                severity=QaSeverity.ERROR,
                message=f"Missing {len(missing_media)} original media file(s): {', '.join(missing_media[:5])}",
                location="word/media/",
                count=len(missing_media),
            )
        )

    orig_ins, orig_del = _count_tracked_changes(ctx.original_parsed_xml)
    cur_ins, cur_del = _count_tracked_changes(ctx.parsed_xml)
    if cur_ins < orig_ins or cur_del < orig_del:
        findings.append(
            QaFinding(
                rule_id="LOSSLESS_PRESERVATION",
                severity=QaSeverity.ERROR,
                message=(
                    f"Tracked changes decreased: w:ins {orig_ins}->{cur_ins}, "
                    f"w:del {orig_del}->{cur_del}."
                ),
                location="word/document.xml",
                count=max(orig_ins - cur_ins, 0) + max(orig_del - cur_del, 0),
            )
        )

    return findings


QA_RULES: tuple[QaRule, ...] = (
    QaRule("OPC_XML_WELLFORMED", "Every XML and .rels entry parses cleanly.", _check_opc_xml_wellformed),
    QaRule("OPC_RELS_INTEGRITY", "Every internal OPC relationship target exists in the archive.", _check_opc_rels_integrity),
    QaRule("STYLE_REAL_HEADINGS", "Headings use real outline styles without fake bold Normal headings.", _check_style_real_headings),
    QaRule("STYLE_DIRECT_FMT_RATIO", "Body paragraphs avoid excessive direct font/size/color overrides.", _check_style_direct_fmt_ratio),
    QaRule("MONOCHROME_ZERO_SHD", "Zero <w:shd> shading elements in active parts when monochrome.", _check_monochrome_zero_shd),
    QaRule("MONOCHROME_ALL_BLACK", "Zero non-contract explicit colors or themed colors when monochrome.", _check_monochrome_all_black),
    QaRule("OMML_ZERO_EMPTY_NODES", "Zero empty OMML argument slots inside math containers.", _check_omml_zero_empty_nodes),
    QaRule("OMML_ZERO_RAW_BACKSLASH", "Zero raw LaTeX backslashes inside <m:t>.", _check_omml_zero_raw_backslash),
    QaRule("TEXT_ZERO_STRAY_MARKDOWN", "Zero unparsed **, $$, or math-like $...$ outside code styles.", _check_text_zero_stray_markdown),
    QaRule("OMML_DISPLAY_SPACING", "Every <m:oMathPara> paragraph uses w:spacing/@w:line='240'.", _check_omml_display_spacing),
    QaRule("BOOKTABS_RULES", "Data tables enforce Booktabs horizontal rules, no vertical lines, tblHeader, and cantSplit.", _check_booktabs_rules),
    QaRule("BOOKTABS_WIDTH_EXACT", "Every table tblGrid sums within ±25 dxa of page content width.", _check_booktabs_width_exact),
    QaRule("FIELDS_UPDATE_ON_OPEN", "Documents with Word fields set <w:updateFields w:val='true'/>.", _check_fields_update_on_open),
    QaRule("FIELDS_NO_ERROR_STRINGS", "Zero Word field error strings in rendered text.", _check_fields_no_error_strings),
    QaRule("LOSSLESS_PRESERVATION", "Comments, media entries, and tracked changes survive remediation.", _check_lossless_preservation),
)


def _compute_stats(ctx: QaContext, findings: list[QaFinding]) -> dict[str, int | float]:
    doc_root = ctx.document_root
    style_map = _build_style_map(ctx.styles_root)
    tables = _top_level_tables(doc_root) if doc_root is not None else []
    data_tables = [t for t in tables if not is_equation_layout_table(t)]
    body_paras = _body_non_table_paragraphs(doc_root) if doc_root is not None else []
    headings = sum(
        1
        for p in body_paras
        if (ps := _get_p_style(p)) is not None
        and (_is_heading_style_id(ps, style_map) or _style_has_outline_lvl(ps, style_map))
    )
    equations = (
        len(doc_root.findall(f".//{mq('oMath')}")) if doc_root is not None else 0
    )
    fields = sum(
        len(root.findall(f".//{wq('fldSimple')}"))
        + sum(
            1
            for fc in root.findall(f".//{wq('fldChar')}")
            if fc.get(wq("fldCharType")) == "begin"
        )
        for entry, root in ctx.parsed_xml.items()
        if HEADER_FOOTER_OR_DOC_RE.match(entry)
    )
    _, _, direct_ratio = _measure_direct_formatting(ctx)

    return {
        "xml_parts": sum(1 for n in ctx.zip_names if _is_xml_entry(n)),
        "paragraphs": len(body_paras),
        "headings": headings,
        "tables": len(tables),
        "data_tables": len(data_tables),
        "equations": equations,
        "fields": fields,
        "direct_rpr_ratio": direct_ratio,
        "errors": sum(1 for f in findings if f.severity == QaSeverity.ERROR),
        "warnings": sum(1 for f in findings if f.severity == QaSeverity.WARNING),
    }


class QaValidationError(RuntimeError):
    """Raised when an automatic QA gate fails on a compiled or remediated .docx."""

    def __init__(self, report: QaReport) -> None:
        self.report = report
        err_summary = "; ".join(
            f"{f.rule_id} ({f.location}): {f.message}"
            for f in report.findings
            if f.severity == QaSeverity.ERROR
        )
        super().__init__(f"QA failed for {report.target}: {err_summary}")


def validate_docx(
    docx_path: Path,
    contract: StyleContract,
    *,
    original_docx: Path | None = None,
    strict: bool = False,
) -> QaReport:
    """Run all declarative OOXML conformance rules against docx_path and return a QaReport."""
    target = Path(docx_path)
    if not target.exists():
        raise FileNotFoundError(f"Target .docx not found: {target}")

    zip_names, parsed_xml, xml_errors = _load_opc_archive(target)

    orig_names: frozenset[str] | None = None
    orig_parsed: dict[str, etree._Element] | None = None
    if original_docx is not None:
        orig_path = Path(original_docx)
        if not orig_path.exists():
            raise FileNotFoundError(f"Original baseline .docx not found: {orig_path}")
        orig_names, orig_parsed, _ = _load_opc_archive(orig_path)

    ctx = QaContext(
        docx_path=target,
        contract=contract,
        zip_names=zip_names,
        parsed_xml=parsed_xml,
        xml_parse_errors=xml_errors,
        original_docx=Path(original_docx) if original_docx is not None else None,
        original_zip_names=orig_names,
        original_parsed_xml=orig_parsed,
    )

    findings: list[QaFinding] = []
    for rule in QA_RULES:
        findings.extend(rule.check(ctx))

    passed = not any(
        f.severity == QaSeverity.ERROR or (strict and f.severity == QaSeverity.WARNING)
        for f in findings
    )
    stats = _compute_stats(ctx, findings)
    return QaReport(
        target=str(target),
        contract_name=contract.name,
        passed=passed,
        stats=stats,
        findings=findings,
    )
