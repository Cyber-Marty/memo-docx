#!/usr/bin/env python3

from __future__ import annotations

import argparse
import hashlib
import json
import math
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from lxml import etree
from PIL import Image, ImageDraw, ImageFont

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from memo_docx.compile import compile_memo
from memo_docx.models import CompileOptions, RemediateOptions
from memo_docx.ooxml import (
    PKG_REL_NS,
    W_NS,
    pack_docx_atomic,
    parse_xml_bytes,
    serialize_xml,
    unpacked_docx,
    wq,
)
from memo_docx.presets import load_contract
from memo_docx.qa import validate_docx
from memo_docx.remediate import remediate_docx
from memo_docx.template_extract import extract_template

EXAMPLES_DIR = Path(__file__).resolve().parent
CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
COMMENTS_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
COMMENTS_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"


def _load_chart_font(size: int, *, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = (
        ("C:/Windows/Fonts/timesbd.ttf", "C:/Windows/Fonts/segoeuib.ttf", "/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf")
        if bold
        else ("C:/Windows/Fonts/times.ttf", "C:/Windows/Fonts/segoeui.ttf", "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf")
    )
    for path in candidates:
        if Path(path).is_file():
            try:
                return ImageFont.truetype(path, size)
            except OSError:
                continue
    return ImageFont.load_default()


def _load_cjk_chart_font(size: int, *, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = (
        (
            "C:/Windows/Fonts/msyhbd.ttc",
            "C:/Windows/Fonts/simhei.ttf",
            "/usr/share/fonts/opentype/noto/NotoSerifCJK-Bold.ttc",
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
            "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
        )
        if bold
        else (
            "C:/Windows/Fonts/msyh.ttc",
            "C:/Windows/Fonts/simsun.ttc",
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
            "/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc",
            "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
        )
    )
    for path in candidates:
        if Path(path).is_file():
            try:
                return ImageFont.truetype(path, size)
            except OSError:
                continue
    return _load_chart_font(size, bold=bold)


def _draw_bilingual_text(
    draw: ImageDraw.ImageDraw,
    xy: tuple[int, int],
    text: str,
    *,
    cjk_font: ImageFont.FreeTypeFont | ImageFont.ImageFont,
    latin_font: ImageFont.FreeTypeFont | ImageFont.ImageFont,
    fill: tuple[int, int, int],
    y_latin_offset: int = 2,
) -> None:
    x, y = xy
    if not text:
        return
    runs: list[tuple[bool, str]] = []
    cur_is_cjk = ord(text[0]) > 127
    buf: list[str] = [text[0]]
    for ch in text[1:]:
        is_cjk = ord(ch) > 127
        if is_cjk == cur_is_cjk:
            buf.append(ch)
        else:
            runs.append((cur_is_cjk, "".join(buf)))
            cur_is_cjk = is_cjk
            buf = [ch]
    runs.append((cur_is_cjk, "".join(buf)))

    cursor_x = float(x)
    for is_cjk, chunk in runs:
        font = cjk_font if is_cjk else latin_font
        dy = 0 if is_cjk else y_latin_offset
        draw.text((int(round(cursor_x)), y + dy), chunk, fill=fill, font=font)
        adv = draw.textlength(chunk, font=font)
        cursor_x += adv


def _set_cell_shading(cell, fill_hex: str) -> None:
    tcpr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tcpr.append(shd)


def _set_grid_borders(table, color_hex: str = "3B82F6") -> None:
    tblpr = table._tbl.tblPr
    bdrs = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "8")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color_hex)
        bdrs.append(el)
    tblpr.append(bdrs)


def _inject_collaboration_metadata(docx_path: Path) -> None:
    with unpacked_docx(docx_path) as staging:
        doc_file = staging / "word" / "document.xml"
        doc_root = parse_xml_bytes(doc_file.read_bytes())
        paras = doc_root.findall(f".//{wq('body')}/{wq('p')}")

        comments_spec = [
            (
                "0",
                1,
                "M. Chen (Staff SRE)",
                "2026-11-18T09:42:00Z",
                "Confirm the $128/hr ($3,072/day) A100 burn rate stays literal text while the P99 formula converts to OMML.",
            ),
            (
                "1",
                3,
                "A. Patel (Inference Lead)",
                "2026-11-18T10:15:00Z",
                "Keep this pre-approved remediation note intact when normalizing the telemetry table below.",
            ),
        ]

        for cid, p_idx, _, _, _ in comments_spec:
            if p_idx >= len(paras):
                continue
            target_p = paras[p_idx]
            c_start = etree.Element(wq("commentRangeStart"))
            c_start.set(wq("id"), cid)
            c_end = etree.Element(wq("commentRangeEnd"))
            c_end.set(wq("id"), cid)
            c_run = etree.Element(wq("r"))
            c_ref = etree.SubElement(c_run, wq("commentReference"))
            c_ref.set(wq("id"), cid)
            ppr = target_p.find(wq("pPr"))
            insert_idx = 1 if ppr is not None else 0
            target_p.insert(insert_idx, c_start)
            target_p.append(c_end)
            target_p.append(c_run)

        if len(paras) > 3:
            collab_p = paras[3]
            ins = etree.Element(wq("ins"))
            ins.set(wq("id"), "4")
            ins.set(wq("author"), "M. Chen (Staff SRE)")
            ins.set(wq("date"), "2026-11-18T09:50:00Z")
            ins_r = etree.SubElement(ins, wq("r"))
            ins_t = etree.SubElement(ins_r, wq("t"))
            ins_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            ins_t.text = " [verified on cluster us-east-gpu-04]"
            cre = collab_p.find(f"{wq('commentRangeEnd')}[@{wq('id')}='1']")
            if cre is not None:
                cre.addprevious(ins)
            else:
                collab_p.append(ins)

        doc_file.write_bytes(serialize_xml(doc_root))

        comments_root = etree.Element(f"{{{W_NS}}}comments", nsmap={"w": W_NS})
        for cid, _, author, date_iso, text in comments_spec:
            c_el = etree.SubElement(comments_root, wq("comment"))
            c_el.set(wq("id"), cid)
            c_el.set(wq("author"), author)
            c_el.set(wq("date"), date_iso)
            cp = etree.SubElement(c_el, wq("p"))
            cr = etree.SubElement(cp, wq("r"))
            ct = etree.SubElement(cr, wq("t"))
            ct.text = text
        (staging / "word" / "comments.xml").write_bytes(serialize_xml(comments_root))

        rels_path = staging / "word" / "_rels" / "document.xml.rels"
        rels_root = parse_xml_bytes(rels_path.read_bytes())
        existing_ids = {el.get("Id") for el in rels_root.findall(f"{{{PKG_REL_NS}}}Relationship")}
        next_idx = 1
        while f"rId{next_idx}" in existing_ids:
            next_idx += 1
        rel = etree.SubElement(rels_root, f"{{{PKG_REL_NS}}}Relationship")
        rel.set("Id", f"rId{next_idx}")
        rel.set("Type", COMMENTS_REL_TYPE)
        rel.set("Target", "comments.xml")
        rels_path.write_bytes(serialize_xml(rels_root))

        ct_path = staging / "[Content_Types].xml"
        ct_root = parse_xml_bytes(ct_path.read_bytes())
        if not any(el.get("PartName") == "/word/comments.xml" for el in ct_root):
            override = etree.SubElement(ct_root, f"{{{CONTENT_TYPES_NS}}}Override")
            override.set("PartName", "/word/comments.xml")
            override.set("ContentType", COMMENTS_CONTENT_TYPE)
            ct_path.write_bytes(serialize_xml(ct_root))

        pack_docx_atomic(staging, docx_path)


def build_example_01() -> dict[str, object]:
    ex_dir = EXAMPLES_DIR / "01-ai-draft-rescue"
    ex_dir.mkdir(parents=True, exist_ok=True)
    messy_path = ex_dir / "messy_ai_draft.docx"
    clean_path = ex_dir / "clean.docx"
    redline_path = ex_dir / "redlined.docx"

    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.59)
    sec.page_height = Cm(27.94)
    sec.left_margin = Cm(2.8)
    sec.right_margin = Cm(2.8)

    def _add_p(
        text: str,
        *,
        font: str = "Calibri",
        size: float = 11.0,
        bold: bool = False,
        rgb: tuple[int, int, int] = (0x1F, 0x29, 0x37),
        shading: str | None = None,
    ) -> None:
        p = doc.add_paragraph()
        if shading:
            ppr = p._p.get_or_add_pPr()
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"), shading)
            ppr.append(shd)
        r = p.add_run(text)
        r.bold = bold
        r.font.name = font
        r.font.size = Pt(size)
        r.font.color.rgb = RGBColor(*rgb)

    _add_p(
        "Paged KV-Cache Fragmentation & P99 Tail-Latency Postmortem",
        font="Arial",
        size=18,
        bold=True,
        rgb=(0x1D, 0x4E, 0xD8),
    )
    _add_p(
        "**Incident Summary**: Under 64-stream burst traffic, contiguous KV allocation triggered "
        "*head-of-line preemption* and pushed tail latency to $P_{99}(B) = \\tau_0 + \\gamma B \\log_2 N$. "
        "Idle reserve capacity burned $128/hr ($3,072/day) across 8xA100 nodes.",
        font="Calibri",
        size=11,
        rgb=(0x33, 0x41, 0x55),
        shading="FEF9C3",
    )
    _add_p(
        "1. Memory Footprint & Internal Fragmentation Model",
        font="Arial",
        size=14,
        bold=True,
        rgb=(0x1E, 0x40, 0xAF),
    )
    _add_p(
        "Pre-allocating maximum sequence length reserves **38.4% unutilized HBM** per request slot. "
        "Switching to 16-token block tables bounds active KV footprint by:",
        font="Calibri",
        size=11,
        rgb=(0x1F, 0x29, 0x37),
    )
    _add_p(
        "$$ M_{\\text{kv}}(B, L) = 2 B L n_{\\text{kv}} d_h s_b + B \\cdot \\Delta_{\\text{block}} $$",
        font="Courier New",
        size=10,
        rgb=(0x99, 0x1B, 0x1B),
    )
    _add_p(
        "1.1 Production 70B Serving Telemetry (8xA100-80GB)",
        font="Arial",
        size=12,
        bold=True,
        rgb=(0x25, 0x63, 0xEB),
    )

    tbl = doc.add_table(rows=5, cols=5)
    _set_grid_borders(tbl, "3B82F6")
    headers = ["Allocator Policy", "Max Batch", "HBM Waste", "P99 TTFT (ms)", "Cost ($/1M tok)"]
    rows = [
        ["Contiguous Static (Baseline)", "24", "38.4%", "412.6", "1.84"],
        ["Dynamic Bucketed (64-tok)", "40", "17.9%", "238.4", "1.19"],
        ["Paged KV (16-tok Blocks)", "68", "3.8%", "119.2", "0.71"],
        ["Paged KV + Prefix Sharing", "84", "2.9%", "94.5", "0.58"],
    ]
    for j, htxt in enumerate(headers):
        cell = tbl.rows[0].cells[j]
        _set_cell_shading(cell, "2563EB")
        run = cell.paragraphs[0].add_run(htxt)
        run.bold = True
        run.font.name = "Arial"
        run.font.size = Pt(10)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for i, rvals in enumerate(rows, start=1):
        fill = "EFF6FF" if i % 2 == 1 else "FFFFFF"
        for j, val in enumerate(rvals):
            cell = tbl.rows[i].cells[j]
            _set_cell_shading(cell, fill)
            run = cell.paragraphs[0].add_run(val)
            run.font.name = "Calibri"
            run.font.size = Pt(10)
            run.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)

    _add_p(
        "**Rollout Decision**: Promote **Paged KV + Prefix Sharing** to production tier-1 clusters; "
        "regression p-value remained 0.004** across all 12 canary shards.",
        font="Calibri",
        size=11,
        rgb=(0x1F, 0x29, 0x37),
    )

    doc.save(str(messy_path))
    _inject_collaboration_metadata(messy_path)

    clean_stats = remediate_docx(
        RemediateOptions(
            input_docx=messy_path,
            output_docx=clean_path,
            preset="monograph",
        )
    )
    redline_stats = remediate_docx(
        RemediateOptions(
            input_docx=messy_path,
            output_docx=redline_path,
            preset="monograph",
            redline=True,
            author="memo-docx",
        )
    )
    return {
        "messy_docx": str(messy_path),
        "clean_docx": str(clean_path),
        "redlined_docx": str(redline_path),
        "clean_stats": clean_stats,
        "redline_stats": redline_stats,
    }


def _draw_dashed_hline(
    draw: ImageDraw.ImageDraw,
    x0: int,
    x1: int,
    y: int,
    *,
    color: tuple[int, int, int],
    width: int = 3,
    dash: int = 16,
    gap: int = 10,
) -> None:
    x = x0
    while x < x1:
        nx = min(x + dash, x1)
        draw.line([(x, y), (nx, y)], fill=color, width=width)
        x = nx + gap


def _generate_walkforward_figure(out_png: Path) -> None:
    scale = 2
    w, h = 1600 * scale, 880 * scale
    img = Image.new("RGB", (w, h), (255, 255, 255))
    draw = ImageDraw.Draw(img)

    f_title = _load_chart_font(28 * scale, bold=True)
    f_lbl = _load_chart_font(21 * scale, bold=True)
    f_tick = _load_chart_font(18 * scale, bold=False)
    f_leg = _load_chart_font(19 * scale, bold=False)

    n_pts = 160
    xs_norm = [i / (n_pts - 1) for i in range(n_pts)]
    eq_adapt: list[float] = [1.0]
    eq_base: list[float] = [1.0]
    for i in range(1, n_pts):
        t = i / n_pts
        stress = -0.0135 if 0.42 <= t <= 0.56 else (0.0045 if t < 0.42 else 0.0052)
        cyc = 0.0055 * math.sin(i * 0.27) + 0.0028 * math.cos(i * 0.13)
        r_base = stress + cyc
        r_adapt = (0.28 * stress if 0.42 <= t <= 0.56 else 1.05 * stress) + 0.62 * cyc + 0.0011
        eq_base.append(eq_base[-1] * (1.0 + r_base))
        eq_adapt.append(eq_adapt[-1] * (1.0 + r_adapt))

    def _dd_series(series: list[float]) -> list[float]:
        peak = series[0]
        dds: list[float] = []
        for val in series:
            if val > peak:
                peak = val
            dds.append((val / peak - 1.0) * 100.0)
        return dds

    dd_adapt = _dd_series(eq_adapt)
    dd_base = _dd_series(eq_base)

    left = 128 * scale
    right = w - 48 * scale
    top1, bot1 = 96 * scale, 468 * scale
    top2, bot2 = 556 * scale, 804 * scale
    pw = right - left

    draw.text(
        (left, 16 * scale),
        "Walk-Forward Cumulative Wealth & Underwater Drawdown (2018-2026 Out-of-Sample)",
        fill=(0, 0, 0),
        font=f_title,
    )
    draw.text((left, top1 - 30 * scale), "Panel A: Cumulative Wealth (Normalized = 1.00x)", fill=(0, 0, 0), font=f_lbl)
    draw.text((left, top2 - 30 * scale), "Panel B: Underwater Drawdown (%)", fill=(0, 0, 0), font=f_lbl)

    sx0 = left + int(0.42 * pw)
    sx1 = left + int(0.56 * pw)
    draw.rectangle([sx0, top1, sx1, bot1], fill=(236, 236, 236))
    draw.rectangle([sx0, top2, sx1, bot2], fill=(236, 236, 236))
    draw.text((sx0 + 10 * scale, top1 + 12 * scale), "Liquidity Shock Window", fill=(60, 60, 60), font=f_tick)

    ymin1, ymax1 = 0.85, max(max(eq_adapt), max(eq_base)) * 1.08

    def _xy1(idx: int, val: float) -> tuple[int, int]:
        x = left + int(xs_norm[idx] * pw)
        y = bot1 - int(((val - ymin1) / (ymax1 - ymin1)) * (bot1 - top1))
        return x, y

    for yv in (1.0, 1.25, 1.5, 1.75, 2.0, 2.25):
        if ymin1 <= yv <= ymax1:
            _, py = _xy1(0, yv)
            draw.line([(left, py), (right, py)], fill=(214, 214, 214), width=2)
            txt = f"{yv:.2f}x"
            tb = draw.textbbox((0, 0), txt, font=f_tick)
            draw.text((left - (tb[2] - tb[0]) - 14 * scale, py - 10 * scale), txt, fill=(30, 30, 30), font=f_tick)

    draw.rectangle([left, top1, right, bot1], outline=(0, 0, 0), width=3)
    pts_base1 = [_xy1(i, v) for i, v in enumerate(eq_base)]
    pts_adapt1 = [_xy1(i, v) for i, v in enumerate(eq_adapt)]
    draw.line(pts_base1, fill=(120, 120, 120), width=4 * scale)
    draw.line(pts_adapt1, fill=(0, 0, 0), width=6 * scale)

    lx, ly = left + 18 * scale, top1 + 18 * scale
    draw.rectangle([lx, ly, lx + 430 * scale, ly + 66 * scale], fill=(255, 255, 255), outline=(90, 90, 90), width=2)
    draw.line([(lx + 14 * scale, ly + 20 * scale), (lx + 54 * scale, ly + 20 * scale)], fill=(0, 0, 0), width=6 * scale)
    draw.text((lx + 66 * scale, ly + 8 * scale), "Regime-Adaptive Vol Target + DD Brake", fill=(0, 0, 0), font=f_leg)
    draw.line([(lx + 14 * scale, ly + 46 * scale), (lx + 54 * scale, ly + 46 * scale)], fill=(120, 120, 120), width=4 * scale)
    draw.text((lx + 66 * scale, ly + 34 * scale), "Unscaled Equal-Weight Benchmark", fill=(70, 70, 70), font=f_leg)

    ymin2, ymax2 = min(-28.0, min(dd_base) - 2.0), 1.8

    def _xy2(idx: int, val: float) -> tuple[int, int]:
        x = left + int(xs_norm[idx] * pw)
        y = bot2 - int(((val - ymin2) / (ymax2 - ymin2)) * (bot2 - top2))
        return x, y

    for yv in (0.0, -8.0, -16.0, -24.0):
        if ymin2 <= yv <= ymax2:
            _, py = _xy2(0, yv)
            draw.line([(left, py), (right, py)], fill=(218, 218, 218), width=2)
            txt = f"{yv:.0f}%"
            tb = draw.textbbox((0, 0), txt, font=f_tick)
            draw.text((left - (tb[2] - tb[0]) - 14 * scale, py - 10 * scale), txt, fill=(30, 30, 30), font=f_tick)

    _, cap_y = _xy2(0, -8.0)
    _draw_dashed_hline(draw, left, right, cap_y, color=(45, 45, 45), width=3 * scale, dash=14 * scale, gap=9 * scale)
    draw.text((right - 235 * scale, cap_y - 26 * scale), "-8.0% Risk Brake Limit", fill=(20, 20, 20), font=f_tick)

    draw.rectangle([left, top2, right, bot2], outline=(0, 0, 0), width=3)
    draw.line([_xy2(i, v) for i, v in enumerate(dd_base)], fill=(120, 120, 120), width=4 * scale)
    draw.line([_xy2(i, v) for i, v in enumerate(dd_adapt)], fill=(0, 0, 0), width=6 * scale)

    years = ["2018", "2019", "2020", "2021", "2022", "2023", "2024", "2025", "2026"]
    for idx, yr in enumerate(years):
        px = left + int((idx / (len(years) - 1)) * pw)
        draw.line([(px, bot2), (px, bot2 + 10 * scale)], fill=(0, 0, 0), width=3)
        tb = draw.textbbox((0, 0), yr, font=f_tick)
        draw.text((px - (tb[2] - tb[0]) // 2, bot2 + 16 * scale), yr, fill=(0, 0, 0), font=f_tick)

    final_img = img.resize((1600, 880), Image.Resampling.LANCZOS)
    out_png.parent.mkdir(parents=True, exist_ok=True)
    final_img.save(out_png, format="PNG", dpi=(300, 300), optimize=True)


def build_example_02() -> dict[str, object]:
    ex_dir = EXAMPLES_DIR / "02-quant-research-briefing"
    data_dir = ex_dir / "data"
    fig_dir = ex_dir / "figures"
    data_dir.mkdir(parents=True, exist_ok=True)
    fig_dir.mkdir(parents=True, exist_ok=True)

    csv_path = data_dir / "walkforward_regimes.csv"
    csv_content = (
        "regime,label,days,ann_return,ann_vol,sharpe,max_dd\n"
        "Expansion,R1 Expansion & Low-Vol,1048,0.164,0.098,1.67,-0.041\n"
        "Transition,R2 Dispersion & Rate Shift,684,0.092,0.104,0.88,-0.058\n"
        "Stress,R3 Liquidity Shock Window,288,0.048,0.089,0.54,-0.064\n"
        "Full_Sample,Adaptive Portfolio (2018-2026),2020,0.123,0.099,1.24,-0.064\n"
        "Benchmark,Unscaled Equal-Weight Baseline,2020,0.084,0.158,0.53,-0.189\n"
    )
    csv_path.write_text(csv_content, encoding="utf-8")

    hashes_path = ex_dir / "hashes.json"
    digest = hashlib.sha256(csv_path.read_bytes()).hexdigest()[:16]
    hashes_path.write_text(
        json.dumps({"data/walkforward_regimes.csv": digest}, indent=2) + "\n",
        encoding="utf-8",
    )

    fig_path = fig_dir / "equity_drawdown.png"
    _generate_walkforward_figure(fig_path)

    bib_path = ex_dir / "references.bib"
    bib_path.write_text(
        "@article{moreira2017volatility,\n"
        "  title   = {Volatility-Managed Portfolios},\n"
        "  author  = {Moreira, Alan and Muir, Tyler},\n"
        "  journal = {The Journal of Finance},\n"
        "  volume  = {72},\n"
        "  number  = {4},\n"
        "  pages   = {1611--1644},\n"
        "  year    = {2017}\n"
        "}\n\n"
        "@article{bailey2014deflated,\n"
        "  title   = {The Deflated Sharpe Ratio: Correcting for Selection Bias, Backtest Overfitting, and Non-Normality},\n"
        "  author  = {Bailey, David H. and L{\\'o}pez de Prado, Marcos},\n"
        "  journal = {The Journal of Portfolio Management},\n"
        "  volume  = {40},\n"
        "  number  = {5},\n"
        "  pages   = {94--107},\n"
        "  year    = {2014}\n"
        "}\n",
        encoding="utf-8",
    )

    memo_md = ex_dir / "memo.md"
    memo_md.write_text(
        "---\n"
        'title: "Walk-Forward Volatility Targeting and Drawdown Control Across Macro Regimes"\n'
        'subtitle: "Causal Out-of-Sample Evaluation on Multi-Asset Futures (2018-2026)"\n'
        'author: "Systematic Risk & Portfolio Engineering"\n'
        'date: "2026-11-24"\n'
        "abstract: |\n"
        "  This briefing evaluates a strictly causal volatility-targeting and drawdown-braking overlay\n"
        "  across 2,020 out-of-sample trading days. All portfolio metrics bind directly to SHA-256\n"
        "  verified CSV artifacts, lifting full-sample Sharpe from\n"
        "  {{csv:data/walkforward_regimes.csv:regime=Benchmark:sharpe:num2}} to\n"
        "  {{csv:data/walkforward_regimes.csv:regime=Full_Sample:sharpe:num2}} while compressing maximum\n"
        "  underwater drawdown from {{csv:data/walkforward_regimes.csv:regime=Benchmark:max_dd:pct1}}\n"
        "  to {{csv:data/walkforward_regimes.csv:regime=Full_Sample:max_dd:pct1}}.\n"
        "---\n\n"
        "# 1. Causal Position Sizing Specification\n\n"
        "Unconditional equal-weight allocations suffer severe left-tail drawdowns when cross-asset\n"
        "correlations spike during liquidity shocks [@moreira2017volatility]. At each close $t$,\n"
        "target leverage $w_t$ scales inversely with exponentially weighted realized volatility\n"
        "$\\hat{\\sigma}_t$ estimated strictly from $I_t = \\{r_{t-H}, \\dots, r_{t-1}\\}$ as defined in\n"
        "@eq:vol_scale:\n\n"
        "$$ w_t^{\\text{raw}} = \\min\\left(w_{\\max}, \\frac{\\sigma^*}{\\sqrt{252 \\cdot \\text{EWMA}_{\\lambda}(r_{I_t}^2)}}\\right) $$ {#eq:vol_scale}\n\n"
        "To enforce a hard underwater capital floor without look-ahead bias, @eq:dd_brake applies a\n"
        "piecewise linear drawdown brake whenever trailing peak-to-trough drawdown $D_t$ approaches\n"
        "the $-8.0\\%$ governance limit:\n\n"
        "$$ w_t = w_t^{\\text{raw}} \\cdot \\max\\left(0.15, 1 - \\frac{|D_t|}{D_{\\max}}\\right), \\quad D_{\\max} = 0.08 $$ {#eq:dd_brake}\n\n"
        "# 2. Walk-Forward Empirical Results\n\n"
        "Selection bias and backtest overfitting remain primary failure modes in quantitative memos\n"
        "[@bailey2014deflated]. Both parameters ($\\sigma^* = 10\\%$, $D_{\\max} = 8\\%$) were frozen prior\n"
        "to the 2018-2026 walk-forward window plotted in @fig:walkforward and tabulated in @tbl:regimes.\n\n"
        "![Out-of-sample cumulative wealth and underwater drawdown trajectory across macro regimes.](figures/equity_drawdown.png){#fig:walkforward width=15.6cm}\n\n"
        "```csv-table\n"
        "source: data/walkforward_regimes.csv\n"
        "id: tbl:regimes\n"
        "caption: Out-of-sample regime attribution and full-sample risk-adjusted performance (2018-2026).\n"
        "columns:\n"
        "  - col: label\n"
        "    header: Regime / Portfolio\n"
        "  - col: days\n"
        "    header: Trading Days\n"
        "    format: int\n"
        "  - col: ann_return\n"
        "    header: Ann. Return\n"
        "    format: pct1\n"
        "  - col: ann_vol\n"
        "    header: Ann. Vol\n"
        "    format: pct1\n"
        "  - col: sharpe\n"
        "    header: Sharpe\n"
        "    format: num2\n"
        "  - col: max_dd\n"
        "    header: Max Drawdown\n"
        "    format: pct1\n"
        "```\n\n"
        "During the liquidity shock window (R3, {{csv:data/walkforward_regimes.csv:regime=Stress:days:int}}\n"
        "days), the drawdown brake capped peak-to-trough loss at\n"
        "{{csv:data/walkforward_regimes.csv:regime=Stress:max_dd:pct1}} while preserving positive carry\n"
        "({{csv:data/walkforward_regimes.csv:regime=Stress:ann_return:pct1}} annualized), saving\n"
        "$14.2k in execution slippage per $10M rebalancing notional.\n\n"
        "# References\n",
        encoding="utf-8",
    )

    out_docx = ex_dir / "briefing.docx"
    compile_res = compile_memo(
        CompileOptions(
            input_md=memo_md,
            output_docx=out_docx,
            preset="monograph",
            bibliography=bib_path,
            csl="en-numeric",
            header_title="Walk-Forward Volatility Targeting & Drawdown Control",
            include_toc=True,
            verify_hashes_manifest=hashes_path,
        )
    )
    strict_rep = validate_docx(out_docx, load_contract("monograph"), strict=True)
    if not strict_rep.passed:
        raise RuntimeError(f"Example 02 strict QA failed: {strict_rep.to_json()}")
    return {
        "memo_md": str(memo_md),
        "figure_png": str(fig_path),
        "briefing_docx": str(out_docx),
        "compile_result": compile_res,
    }


def _build_corporate_exemplar(path: Path) -> None:
    navy = RGBColor(0x1B, 0x36, 0x5D)
    slate = RGBColor(0x1E, 0x29, 0x3B)

    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(2.2)
    sec.right_margin = Cm(2.2)
    sec.different_first_page_header_footer = True

    hdr_p = sec.header.paragraphs[0]
    hdr_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hdr_p.add_run("Cloud FinOps Architecture Review")
    hr.font.name = "Georgia"
    hr.font.size = Pt(8.5)
    hr.font.color.rgb = navy

    normal_st = doc.styles["Normal"]
    normal_st.font.name = "Georgia"
    normal_st.font.size = Pt(10.0)
    normal_st.font.color.rgb = slate

    for lvl, sz in ((1, 13.5), (2, 11.5), (3, 10.0)):
        hst = doc.styles[f"Heading {lvl}"]
        hst.font.name = "Georgia"
        hst.font.size = Pt(sz)
        hst.font.bold = True
        hst.font.color.rgb = navy

    h1 = doc.add_heading("1. Branded Exemplar Section", level=1)
    h1_ppr = h1._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bot = OxmlElement("w:bottom")
    bot.set(qn("w:val"), "single")
    bot.set(qn("w:sz"), "8")
    bot.set(qn("w:space"), "3")
    bot.set(qn("w:color"), "1B365D")
    pbdr.append(bot)
    h1_ppr.append(pbdr)

    p = doc.add_paragraph("Corporate body prose set in 10pt Georgia on Slate #1E293B.")
    for r in p.runs:
        r.font.color.rgb = slate

    tbl = doc.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "Tier"
    tbl.cell(0, 1).text = "Budget"
    tbl.cell(1, 0).text = "Production"
    tbl.cell(1, 1).text = "$140k"
    for tc in tbl.rows[0].cells:
        _set_cell_shading(tc, "F1F5F9")

    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))


def build_example_03() -> dict[str, object]:
    ex_dir = EXAMPLES_DIR / "03-corporate-brand-template"
    ex_dir.mkdir(parents=True, exist_ok=True)
    exemplar_path = ex_dir / "corporate_exemplar.docx"
    extracted_dir = ex_dir / "extracted"

    _build_corporate_exemplar(exemplar_path)
    contract_json, ref_docx = extract_template(exemplar_path, extracted_dir, name="navy_executive")

    csv_path = ex_dir / "finops_tiers.csv"
    csv_path.write_text(
        "cluster,on_demand_k,committed_k,effective_k,savings_pct\n"
        "Training-GPU-Pool,218.4,141.0,126.8,0.419\n"
        "Realtime-Inference,164.0,118.5,104.2,0.365\n"
        "Feature-Pipeline,78.6,59.2,52.1,0.337\n"
        "Total-Q4-RunRate,461.0,318.7,283.1,0.386\n",
        encoding="utf-8",
    )

    memo_md = ex_dir / "executive_memo.md"
    memo_md.write_text(
        "---\n"
        'title: "Q4 Cloud FinOps & Spot Capacity Allocation Memorandum"\n'
        'subtitle: "Executive Infrastructure Review Using Extracted Corporate Brand Contract"\n'
        'author: "Platform Economics Group"\n'
        'date: "2026-11-28"\n'
        "---\n\n"
        "# 1. Blended Capacity Cost Model\n\n"
        "By combining 1-year committed reservations ($w_c$) with checkpointed spot capacity ($w_s$),\n"
        "blended unit compute cost $C_{\\text{eff}}$ satisfies @eq:blended_cost while holding monthly\n"
        "on-demand spillover below $35k ($420k annualized):\n\n"
        "$$ C_{\\text{eff}} = C_{\\text{od}} \\left(1 - w_c \\delta_c - w_s \\eta_s (1 - \\pi_{\\text{preempt}})\\right) $$ {#eq:blended_cost}\n\n"
        "## 1.1 Q4 Cluster Spend Breakdown\n\n"
        "Table @tbl:finops summarizes monthly run-rate spend across production workloads, achieving\n"
        "{{csv:finops_tiers.csv:cluster=Total-Q4-RunRate:savings_pct:pct1}} aggregate reduction.\n\n"
        "```csv-table\n"
        "source: finops_tiers.csv\n"
        "id: tbl:finops\n"
        "caption: Monthly cloud compute spend ($k USD) before and after spot-orchestration rollout.\n"
        "columns:\n"
        "  - col: cluster\n"
        "    header: Workload Pool\n"
        "  - col: on_demand_k\n"
        "    header: On-Demand ($k)\n"
        "    format: num1\n"
        "  - col: committed_k\n"
        "    header: Committed ($k)\n"
        "    format: num1\n"
        "  - col: effective_k\n"
        "    header: Blended ($k)\n"
        "    format: num1\n"
        "  - col: savings_pct\n"
        "    header: Net Savings\n"
        "    format: pct1\n"
        "```\n",
        encoding="utf-8",
    )

    branded_out = ex_dir / "branded_executive_memo.docx"
    compile_res = compile_memo(
        CompileOptions(
            input_md=memo_md,
            output_docx=branded_out,
            contract_path=contract_json,
            reference_docx=ref_docx,
            header_title="Cloud FinOps Architecture Review",
        )
    )
    brand_contract = load_contract(contract_path=contract_json)
    strict_rep = validate_docx(branded_out, brand_contract, strict=True)
    if not strict_rep.passed:
        raise RuntimeError(f"Example 03 strict QA failed: {strict_rep.to_json()}")

    board_draft = ex_dir / "corporate_board_draft.docx"
    surgical_out = ex_dir / "surgical_board_redline.docx"
    _build_corporate_surgical_draft(board_draft)
    surgical_stats = remediate_docx(
        RemediateOptions(
            input_docx=board_draft,
            output_docx=surgical_out,
            surgical=True,
            redline=True,
            author="memo-docx",
        )
    )
    return {
        "exemplar_docx": str(exemplar_path),
        "contract_json": str(contract_json),
        "reference_docx": str(ref_docx),
        "branded_docx": str(branded_out),
        "board_draft_docx": str(board_draft),
        "surgical_redline_docx": str(surgical_out),
        "monochrome": brand_contract.monochrome,
        "h1_color_hex": brand_contract.h1.color_hex,
        "compile_result": compile_res,
        "surgical_stats": surgical_stats,
    }


def _build_corporate_surgical_draft(path: Path) -> None:
    navy = RGBColor(0x1B, 0x36, 0x5D)
    slate = RGBColor(0x1E, 0x29, 0x3B)

    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(2.6)
    sec.right_margin = Cm(2.6)

    pt = doc.add_paragraph()
    rt = pt.add_run("Q4 FinOps Board Update: Checkpointed Spot Rollout")
    rt.bold = True
    rt.font.name = "Georgia"
    rt.font.size = Pt(16.5)
    rt.font.color.rgb = navy

    h1 = doc.add_heading("", level=1)
    rh = h1.add_run("1. Unit Economics & Preemption Hedge")
    rh.font.name = "Georgia"
    rh.font.color.rgb = navy

    p1 = doc.add_paragraph()
    r1 = p1.add_run(
        "**Executive Action**: Shift 65% of batch GPU training onto checkpointed spot pools, "
        "holding *effective preemption overhead* under "
        "$C_{\\text{net}} = C_{\\text{od}}(1 - w_s \\eta_s + \\pi_p \\tau_{\\text{ckpt}})$ "
        "with spillover cap $35k/mo ($420k annualized) and canary significance 0.003**."
    )
    r1.font.name = "Georgia"
    r1.font.size = Pt(10.0)
    r1.font.color.rgb = slate

    tbl = doc.add_table(rows=3, cols=4)
    headers = ["Workload Tier", "Baseline ($k)", "Post-Rollout ($k)", "Net Delta"]
    rows = [
        ["Training GPU Pool", "218.4", "126.8", "-41.9%"],
        ["Realtime Inference", "164.0", "104.2", "-36.5%"],
    ]
    for j, htxt in enumerate(headers):
        cell = tbl.rows[0].cells[j]
        _set_cell_shading(cell, "1B365D")
        rn = cell.paragraphs[0].add_run(htxt)
        rn.bold = True
        rn.font.name = "Georgia"
        rn.font.size = Pt(9.0)
        rn.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for i, rvals in enumerate(rows, start=1):
        for j, val in enumerate(rvals):
            cell = tbl.rows[i].cells[j]
            rn = cell.paragraphs[0].add_run(val)
            rn.font.name = "Georgia"
            rn.font.size = Pt(9.0)
            rn.font.color.rgb = slate

    doc.save(str(path))

    with unpacked_docx(path) as staging:
        doc_file = staging / "word" / "document.xml"
        doc_root = parse_xml_bytes(doc_file.read_bytes())
        paras = doc_root.findall(f".//{wq('body')}/{wq('p')}")
        target_p = paras[2]
        cs = etree.Element(wq("commentRangeStart"))
        cs.set(wq("id"), "0")
        ce = etree.Element(wq("commentRangeEnd"))
        ce.set(wq("id"), "0")
        cr = etree.Element(wq("r"))
        etree.SubElement(cr, wq("commentReference")).set(wq("id"), "0")
        target_p.insert(0, cs)
        target_p.append(ce)
        target_p.append(cr)
        doc_file.write_bytes(serialize_xml(doc_root))

        comments_root = etree.Element(f"{{{W_NS}}}comments", nsmap={"w": W_NS})
        cel = etree.SubElement(comments_root, wq("comment"))
        cel.set(wq("id"), "0")
        cel.set(wq("author"), "L. Morgan (VP FinOps)")
        cel.set(wq("date"), "2026-11-29T16:20:00Z")
        cp = etree.SubElement(cel, wq("p"))
        etree.SubElement(etree.SubElement(cp, wq("r")), wq("t")).text = (
            "Fix the pasted LLM formula and Markdown stars only; keep our Navy board table and margins untouched."
        )
        (staging / "word" / "comments.xml").write_bytes(serialize_xml(comments_root))

        rels_path = staging / "word" / "_rels" / "document.xml.rels"
        rels_root = parse_xml_bytes(rels_path.read_bytes())
        rel = etree.SubElement(rels_root, f"{{{PKG_REL_NS}}}Relationship")
        rel.set("Id", "rId98")
        rel.set("Type", COMMENTS_REL_TYPE)
        rel.set("Target", "comments.xml")
        rels_path.write_bytes(serialize_xml(rels_root))

        ct_path = staging / "[Content_Types].xml"
        ct_root = parse_xml_bytes(ct_path.read_bytes())
        ov = etree.SubElement(ct_root, f"{{{CONTENT_TYPES_NS}}}Override")
        ov.set("PartName", "/word/comments.xml")
        ov.set("ContentType", COMMENTS_CONTENT_TYPE)
        ct_path.write_bytes(serialize_xml(ct_root))

        pack_docx_atomic(staging, path)


def _generate_zh_vwap_figure(out_png: Path) -> None:
    scale = 2
    w, h = 1600 * scale, 840 * scale
    img = Image.new("RGB", (w, h), (255, 255, 255))
    draw = ImageDraw.Draw(img)

    f_title_cjk = _load_cjk_chart_font(27 * scale, bold=True)
    f_title_lat = _load_chart_font(28 * scale, bold=True)
    f_lbl_cjk = _load_cjk_chart_font(20 * scale, bold=True)
    f_lbl_lat = _load_chart_font(21 * scale, bold=True)
    f_tick = _load_chart_font(18 * scale, bold=False)
    f_leg_cjk = _load_cjk_chart_font(18 * scale, bold=False)
    f_leg_lat = _load_chart_font(19 * scale, bold=False)

    left = 128 * scale
    right = w - 48 * scale
    top1, bot1 = 96 * scale, 438 * scale
    top2, bot2 = 528 * scale, 766 * scale
    pw = right - left

    _draw_bilingual_text(
        draw,
        (left, 16 * scale),
        "日内自适应 VWAP 累计成交轨迹与分时段冲击滑点对比 (沪深 300 样本外实测)",
        cjk_font=f_title_cjk,
        latin_font=f_title_lat,
        fill=(0, 0, 0),
        y_latin_offset=3 * scale,
    )
    _draw_bilingual_text(
        draw,
        (left, top1 - 30 * scale),
        "面板 A：日内连续竞价累计成交进度与市场换手分布 (%)",
        cjk_font=f_lbl_cjk,
        latin_font=f_lbl_lat,
        fill=(0, 0, 0),
        y_latin_offset=2 * scale,
    )
    _draw_bilingual_text(
        draw,
        (left, top2 - 30 * scale),
        "面板 B：累计到达价执行滑点 (Arrival Slippage, bps)",
        cjk_font=f_lbl_cjk,
        latin_font=f_lbl_lat,
        fill=(0, 0, 0),
        y_latin_offset=2 * scale,
    )

    n_pts = 120
    xs = [i / (n_pts - 1) for i in range(n_pts)]
    twap_prog = [100.0 * u for u in xs]
    vwap_prog = [100.0 * (u + 0.085 * math.sin(2.0 * math.pi * u)) for u in xs]
    twap_slip = [0.4 + 6.44 * (u**0.82) + 0.35 * math.sin(9.0 * u) for u in xs]
    vwap_slip = [0.25 + 2.93 * (u**0.76) + 0.18 * math.sin(9.0 * u) for u in xs]

    n_bars = 24
    bar_slot = pw / n_bars
    for bi in range(n_bars):
        u_mid = (bi + 0.5) / n_bars
        vol_u = 0.14 + 0.34 * ((2.0 * u_mid - 1.0) ** 2)
        bx0 = left + int(bi * bar_slot + 3 * scale)
        bx1 = left + int((bi + 1) * bar_slot - 3 * scale)
        by0 = bot1 - int(vol_u * (bot1 - top1))
        draw.rectangle([bx0, by0, bx1, bot1], fill=(235, 238, 242))

    sx0 = left + int(0.46 * pw)
    sx1 = left + int(0.54 * pw)
    draw.rectangle([sx0, top1, sx1, bot1], fill=(226, 229, 234))
    draw.rectangle([sx0, top2, sx1, bot2], fill=(236, 238, 241))
    _draw_bilingual_text(
        draw,
        (sx0 + 6 * scale, top1 + 12 * scale),
        "午盘换手低谷",
        cjk_font=f_leg_cjk,
        latin_font=f_leg_lat,
        fill=(55, 55, 55),
    )

    for yv in (0, 25, 50, 75, 100):
        py = bot1 - int((yv / 100.0) * (bot1 - top1))
        draw.line([(left, py), (right, py)], fill=(212, 212, 212), width=2)
        txt = f"{yv}%"
        tb = draw.textbbox((0, 0), txt, font=f_tick)
        draw.text((left - (tb[2] - tb[0]) - 14 * scale, py - 10 * scale), txt, fill=(30, 30, 30), font=f_tick)

    draw.rectangle([left, top1, right, bot1], outline=(0, 0, 0), width=3)
    draw.line(
        [(left + int(xs[i] * pw), bot1 - int((twap_prog[i] / 100.0) * (bot1 - top1))) for i in range(n_pts)],
        fill=(120, 120, 120),
        width=4 * scale,
    )
    draw.line(
        [(left + int(xs[i] * pw), bot1 - int((vwap_prog[i] / 100.0) * (bot1 - top1))) for i in range(n_pts)],
        fill=(0, 0, 0),
        width=6 * scale,
    )

    lx, ly = left + 18 * scale, top1 + 18 * scale
    draw.rectangle([lx, ly, lx + 368 * scale, ly + 68 * scale], fill=(255, 255, 255), outline=(85, 85, 85), width=2)
    draw.line([(lx + 14 * scale, ly + 21 * scale), (lx + 54 * scale, ly + 21 * scale)], fill=(0, 0, 0), width=6 * scale)
    _draw_bilingual_text(
        draw,
        (lx + 66 * scale, ly + 8 * scale),
        "自适应盘口失衡 VWAP 轨迹",
        cjk_font=f_leg_cjk,
        latin_font=f_leg_lat,
        fill=(0, 0, 0),
        y_latin_offset=2 * scale,
    )
    draw.line([(lx + 14 * scale, ly + 47 * scale), (lx + 54 * scale, ly + 47 * scale)], fill=(120, 120, 120), width=4 * scale)
    _draw_bilingual_text(
        draw,
        (lx + 66 * scale, ly + 35 * scale),
        "等权时间均分 TWAP 基线",
        cjk_font=f_leg_cjk,
        latin_font=f_leg_lat,
        fill=(65, 65, 65),
        y_latin_offset=2 * scale,
    )

    ymax2 = 8.0
    for yv in (0.0, 2.0, 4.0, 6.0, 8.0):
        py = bot2 - int((yv / ymax2) * (bot2 - top2))
        draw.line([(left, py), (right, py)], fill=(212, 212, 212), width=2)
        txt = f"{yv:.1f}"
        tb = draw.textbbox((0, 0), txt, font=f_tick)
        draw.text((left - (tb[2] - tb[0]) - 14 * scale, py - 10 * scale), txt, fill=(30, 30, 30), font=f_tick)

    cap_y = bot2 - int((4.0 / ymax2) * (bot2 - top2))
    _draw_dashed_hline(draw, left, right, cap_y, color=(45, 45, 45), width=3 * scale, dash=14 * scale, gap=9 * scale)
    _draw_bilingual_text(
        draw,
        (right - 224 * scale, cap_y - 28 * scale),
        "4.0 bps 风控预警阈值",
        cjk_font=f_leg_cjk,
        latin_font=f_leg_lat,
        fill=(20, 20, 20),
        y_latin_offset=2 * scale,
    )

    draw.rectangle([left, top2, right, bot2], outline=(0, 0, 0), width=3)
    draw.line(
        [(left + int(xs[i] * pw), bot2 - int((twap_slip[i] / ymax2) * (bot2 - top2))) for i in range(n_pts)],
        fill=(125, 125, 125),
        width=4 * scale,
    )
    draw.line(
        [(left + int(xs[i] * pw), bot2 - int((vwap_slip[i] / ymax2) * (bot2 - top2))) for i in range(n_pts)],
        fill=(0, 0, 0),
        width=6 * scale,
    )

    sessions = ["09:30", "10:00", "10:30", "11:00", "11:30/13:00", "13:30", "14:00", "14:30", "15:00"]
    for idx, sess in enumerate(sessions):
        px = left + int((idx / (len(sessions) - 1)) * pw)
        draw.line([(px, bot2), (px, bot2 + 10 * scale)], fill=(0, 0, 0), width=3)
        tb = draw.textbbox((0, 0), sess, font=f_tick)
        draw.text((px - (tb[2] - tb[0]) // 2, bot2 + 16 * scale), sess, fill=(0, 0, 0), font=f_tick)

    final_img = img.resize((1600, 840), Image.Resampling.LANCZOS)
    out_png.parent.mkdir(parents=True, exist_ok=True)
    final_img.save(out_png, format="PNG", dpi=(300, 300), optimize=True)


def _build_zh_surgical_draft(path: Path) -> None:
    navy = RGBColor(0x1B, 0x36, 0x5D)
    slate = RGBColor(0x1E, 0x29, 0x3B)

    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(2.5)
    sec.right_margin = Cm(2.5)

    pt = doc.add_paragraph()
    rt = pt.add_run("投研风控委员会周报：日内自适应 VWAP 上线审批")
    rt.bold = True
    rt.font.name = "Microsoft YaHei"
    rt.font.size = Pt(16.0)
    rt.font.color.rgb = navy

    h1 = doc.add_heading("", level=1)
    rh = h1.add_run("1. 冲击成本压缩与盘口风控核验")
    rh.font.name = "Microsoft YaHei"
    rh.font.color.rgb = navy

    p1 = doc.add_paragraph()
    r1 = p1.add_run(
        "**核心结论**：基于 *五档盘口订单流失衡度* 动态调节子单参与率，将瞬时价格冲击限制在 "
        "$I_k = \\eta \\sigma_k (v_k / V_k)^{\\gamma} + \\kappa \\cdot \\text{OFI}_k$ 上界之内，"
        "单笔 $10M 规模 QFII 母单节约冲击成本约 $3,660，样本外显著性达到 0.002**。"
    )
    r1.font.name = "Microsoft YaHei"
    r1.font.size = Pt(10.5)
    r1.font.color.rgb = slate

    tbl = doc.add_table(rows=3, cols=4)
    headers = ["执行通道", "TWAP 滑点 (bps)", "自适应 VWAP (bps)", "净降幅"]
    rows = [
        ["沪深 300 蓝筹篮子", "6.84", "3.18", "-53.5%"],
        ["中证 500 流动性分层", "9.42", "4.85", "-48.5%"],
    ]
    for j, htxt in enumerate(headers):
        cell = tbl.rows[0].cells[j]
        _set_cell_shading(cell, "1B365D")
        rn = cell.paragraphs[0].add_run(htxt)
        rn.bold = True
        rn.font.name = "Microsoft YaHei"
        rn.font.size = Pt(9.5)
        rn.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for i, rvals in enumerate(rows, start=1):
        for j, val in enumerate(rvals):
            cell = tbl.rows[i].cells[j]
            rn = cell.paragraphs[0].add_run(val)
            rn.font.name = "Microsoft YaHei"
            rn.font.size = Pt(9.5)
            rn.font.color.rgb = slate

    doc.save(str(path))

    with unpacked_docx(path) as staging:
        doc_file = staging / "word" / "document.xml"
        doc_root = parse_xml_bytes(doc_file.read_bytes())
        paras = doc_root.findall(f".//{wq('body')}/{wq('p')}")
        target_p = paras[2]
        cs = etree.Element(wq("commentRangeStart"))
        cs.set(wq("id"), "0")
        ce = etree.Element(wq("commentRangeEnd"))
        ce.set(wq("id"), "0")
        cr = etree.Element(wq("r"))
        cref = etree.SubElement(cr, wq("commentReference"))
        cref.set(wq("id"), "0")
        ppr = target_p.find(wq("pPr"))
        ins_idx = (list(target_p).index(ppr) + 1) if ppr is not None else 0
        target_p.insert(ins_idx, cs)
        target_p.append(ce)
        target_p.append(cr)
        doc_file.write_bytes(serialize_xml(doc_root))

        comments_root = etree.Element(wq("comments"))
        cel = etree.SubElement(comments_root, wq("comment"))
        cel.set(wq("id"), "0")
        cel.set(wq("author"), "李总监 (风控委员会)")
        cel.set(wq("initials"), "LZ")
        cel.set(wq("date"), "2026-12-02T10:15:00Z")
        cp = etree.SubElement(cel, wq("p"))
        crun = etree.SubElement(cp, wq("r"))
        ct = etree.SubElement(crun, wq("t"))
        ct.text = "请保留深蓝表头与 0.002** 显著性星号，仅将裸 LaTeX 公式与 **粗体** 转为修订留痕。"
        (staging / "word" / "comments.xml").write_bytes(serialize_xml(comments_root))

        rels_path = staging / "word" / "_rels" / "document.xml.rels"
        rels_root = parse_xml_bytes(rels_path.read_bytes())
        used = {r.get("Id") for r in rels_root.findall(f"{{{PKG_REL_NS}}}Relationship")}
        n = 1
        while f"rId{n}" in used:
            n += 1
        rel = etree.SubElement(rels_root, f"{{{PKG_REL_NS}}}Relationship")
        rel.set("Id", f"rId{n}")
        rel.set("Type", COMMENTS_REL_TYPE)
        rel.set("Target", "comments.xml")
        rels_path.write_bytes(serialize_xml(rels_root))

        ct_path = staging / "[Content_Types].xml"
        ct_root = parse_xml_bytes(ct_path.read_bytes())
        ov = etree.SubElement(ct_root, f"{{{CONTENT_TYPES_NS}}}Override")
        ov.set("PartName", "/word/comments.xml")
        ov.set("ContentType", COMMENTS_CONTENT_TYPE)
        ct_path.write_bytes(serialize_xml(ct_root))

        pack_docx_atomic(staging, path)


def build_example_04() -> dict[str, object]:
    ex_dir = EXAMPLES_DIR / "04-zh-quant-execution-spec"
    data_dir = ex_dir / "data"
    fig_dir = ex_dir / "figures"
    data_dir.mkdir(parents=True, exist_ok=True)
    fig_dir.mkdir(parents=True, exist_ok=True)

    csv_path = data_dir / "execution_benchmarks.csv"
    csv_path.write_text(
        "algo_id,algo_name,parent_orders,fill_rate,arrival_slip_bps,temp_impact_bps,ir_gain\n"
        "TWAP,等权时间均分 TWAP 基线,1860,0.996,6.84,4.31,0.00\n"
        "POV10,固定参与率 POV (10%),1860,0.971,5.39,3.42,0.41\n"
        "AC_STATIC,Almgren-Chriss 静态轨迹,1860,0.989,4.26,2.68,0.89\n"
        "ADAPT_VWAP,自适应盘口失衡 VWAP,1860,0.995,3.18,1.74,1.62\n",
        encoding="utf-8",
    )
    hashes_path = ex_dir / "hashes.json"
    digest = hashlib.sha256(csv_path.read_bytes()).hexdigest()[:16]
    hashes_path.write_text(
        json.dumps({"data/execution_benchmarks.csv": digest}, indent=2) + "\n",
        encoding="utf-8",
    )

    fig_path = fig_dir / "slippage_trajectory.png"
    _generate_zh_vwap_figure(fig_path)

    bib_path = ex_dir / "references.bib"
    bib_path.write_text(
        "@article{almgren2001optimal,\n"
        "  title   = {Optimal Execution of Portfolio Transactions},\n"
        "  author  = {Almgren, Robert and Chriss, Neil},\n"
        "  journal = {Journal of Risk},\n"
        "  volume  = {3},\n"
        "  number  = {2},\n"
        "  pages   = {5--40},\n"
        "  year    = {2001}\n"
        "}\n\n"
        "@article{cont2014price,\n"
        "  title   = {The Price Impact of Order Book Events},\n"
        "  author  = {Cont, Rama and Kukanov, Arseniy and Stoikov, Sasha},\n"
        "  journal = {Journal of Financial Econometrics},\n"
        "  volume  = {12},\n"
        "  number  = {1},\n"
        "  pages   = {47--88},\n"
        "  year    = {2014}\n"
        "}\n\n"
        "@article{shi2019microstructure,\n"
        "  title   = {中国股票市场限价订单簿失衡与短期价格冲击研究},\n"
        "  author  = {施东晖 and 孙培源},\n"
        "  journal = {金融研究},\n"
        "  number  = {4},\n"
        "  pages   = {152--168},\n"
        "  year    = {2019}\n"
        "}\n",
        encoding="utf-8",
    )

    memo_md = ex_dir / "memo.md"
    memo_md.write_text(
        "---\n"
        'title: "日内自适应 VWAP 拆单冲击成本与微观结构风控说明书"\n'
        'subtitle: "基于五档盘口订单流失衡度 (OFI) 的因果拆单轨迹与样本外实证"\n'
        'author: "量化微观结构与算法执行工程组"\n'
        'date: "2026-12-02"\n'
        "abstract: |\n"
        "  本说明书评估一种严格满足因果边界的日内自适应 VWAP 拆单算法。在 {{csv:data/execution_benchmarks.csv:algo_id=ADAPT_VWAP:parent_orders:int}} 笔母单样本外回测中，算法将到达价执行滑点从等权 TWAP 基线的 {{csv:data/execution_benchmarks.csv:algo_id=TWAP:arrival_slip_bps:num2}} bps 压缩至 {{csv:data/execution_benchmarks.csv:algo_id=ADAPT_VWAP:arrival_slip_bps:num2}} bps，成交完成率保持在 {{csv:data/execution_benchmarks.csv:algo_id=ADAPT_VWAP:fill_rate:pct1}}。\n"
        "---\n\n"
        "# 1. 瞬时冲击核与盘口失衡度动态参与率\n\n"
        "经典静态拆单轨迹假设日内流动性呈确定性分布 [@almgren2001optimal; @shi2019microstructure]，但在午盘换手低谷与尾盘竞价窗口容易遭受逆向选择。设第 $k$ 个切片内的子单速率为 $v_k$、市场同期成交量为 $V_k$、截面波动率为 $\\sigma_k$，瞬时价格冲击成本 $I_k$ 由 @eq:impact 给出：\n\n"
        "$$ I_k = \\eta \\sigma_k \\left(\\frac{v_k}{V_k}\\right)^{\\gamma} + \\kappa \\cdot \\text{OFI}_k, \\qquad 0 < \\gamma < 1 $$ {#eq:impact}\n\n"
        "结合短周期盘口订单流失衡度 $\\text{OFI}_k$ 对短期均价偏移的线性预测力 [@cont2014price]，@eq:pov 在严格不突破单切片风控上限的前提下动态调节目标参与率 $\\rho_k^*$：\n\n"
        "$$ \\rho_k^* = \\text{clip}\\!\\left(\\rho_0 \\cdot \\left(1 + \\lambda \\cdot \\text{sign}(q)\\,\\widehat{\\text{OFI}}_{k-1}\\right),\\ \\rho_{\\min},\\ \\rho_{\\max}\\right) $$ {#eq:pov}\n\n"
        "# 2. 样本外执行滑点与归因对比\n\n"
        "@fig:slip 展示了自适应拆单轨迹与等权 TWAP 在早尾盘高换手窗口的成交进度差异及累计冲击收敛路径；@tbl:exec 汇总了四类执行算法的样本外滑点与信息比率增益，单笔 $10M 规模 QFII 母单平均节约执行冲击成本约 $3,660。\n\n"
        "![日内累计成交进度与到达价执行滑点收敛轨迹对比](figures/slippage_trajectory.png){#fig:slip width=15.6cm}\n\n"
        "```csv-table\n"
        "source: data/execution_benchmarks.csv\n"
        "id: tbl:exec\n"
        "caption: 四类日内拆单算法样本外执行滑点与完成率汇总\n"
        "note: 表中全部指标由 SHA-256 清单核验后自动绑定注入，滑点单位为基点 (1 bps = 0.01%)。\n"
        "columns:\n"
        "  - col: algo_name\n"
        "    header: 执行算法\n"
        "  - col: parent_orders\n"
        "    header: 母单笔数\n"
        "    format: int\n"
        "  - col: fill_rate\n"
        "    header: 完成率\n"
        "    format: pct1\n"
        "  - col: arrival_slip_bps\n"
        "    header: 到达价滑点 (bps)\n"
        "    format: num2\n"
        "  - col: temp_impact_bps\n"
        "    header: 瞬时冲击 (bps)\n"
        "    format: num2\n"
        "  - col: ir_gain\n"
        "    header: 执行 IR 增益\n"
        "    format: signed_num2\n"
        "```\n\n"
        "# 参考文献\n",
        encoding="utf-8",
    )

    out_docx = ex_dir / "vwap_execution_spec.docx"
    compile_res = compile_memo(
        CompileOptions(
            input_md=memo_md,
            output_docx=out_docx,
            preset="monograph",
            bibliography=bib_path,
            csl="zh-gbt7714",
            header_title="日内自适应 VWAP 拆单冲击成本与微观结构风控说明书",
            include_toc=True,
            verify_hashes_manifest=hashes_path,
        )
    )
    strict_rep = validate_docx(out_docx, load_contract("monograph"), strict=True)
    if not strict_rep.passed:
        raise RuntimeError(f"Example 04 strict QA failed: {strict_rep.to_json()}")

    zh_draft = ex_dir / "zh_messy_draft.docx"
    zh_surgical = ex_dir / "zh_surgical_redline.docx"
    _build_zh_surgical_draft(zh_draft)
    zh_surgical_stats = remediate_docx(
        RemediateOptions(
            input_docx=zh_draft,
            output_docx=zh_surgical,
            surgical=True,
            redline=True,
            author="memo-docx",
        )
    )
    return {
        "memo_md": str(memo_md),
        "figure_png": str(fig_path),
        "spec_docx": str(out_docx),
        "zh_draft_docx": str(zh_draft),
        "zh_surgical_docx": str(zh_surgical),
        "compile_result": compile_res,
        "zh_surgical_stats": zh_surgical_stats,
    }


def build_all_examples() -> dict[str, object]:
    return {
        "01_ai_draft_rescue": build_example_01(),
        "02_quant_research_briefing": build_example_02(),
        "03_corporate_brand_template": build_example_03(),
        "04_zh_quant_execution_spec": build_example_04(),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Build and QA-verify all memo-docx showcase examples.")
    parser.add_argument("--json", action="store_true", help="Print full JSON summary.")
    args = parser.parse_args()

    summary = build_all_examples()
    if args.json:
        print(json.dumps(summary, indent=2))
    else:
        print(
            json.dumps(
                {
                    "status": "ok",
                    "examples": list(summary.keys()),
                },
                indent=2,
            )
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
