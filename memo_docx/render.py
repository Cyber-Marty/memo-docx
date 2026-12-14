"""Isolated cross-platform visual renderer, layout inspector, and before/after diff engine."""

from __future__ import annotations

import importlib.util
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Sequence

from PIL import Image, ImageChops, ImageDraw, ImageFont

from memo_docx.models import RenderReport, StyleContract, VisualDiffReport

BLANK_INK_RATIO_THRESHOLD = 0.0005
BLANK_DARK_PIXEL_LIMIT = 240
MARGIN_DARK_PIXEL_LIMIT = 220
MARGIN_OUTER_FRACTION = 0.90
MARGIN_MIN_DARK_PIXELS = 4
PAGE_NUM_RE = re.compile(r"(\d+)\.png$", re.IGNORECASE)


def find_soffice() -> Path | None:
    """Locate LibreOffice CLI, preferring soffice.com on Windows to avoid GUI console detachment."""
    env_override = os.environ.get("MEMO_DOCX_SOFFICE")
    if env_override:
        p = Path(env_override)
        if p.is_file():
            return p.resolve()

    if sys.platform == "win32":
        direct_com = shutil.which("soffice.com")
        if direct_com:
            return Path(direct_com).resolve()

        candidates = [
            Path("C:/Program Files/LibreOffice/program/soffice.com"),
            Path("C:/Program Files (x86)/LibreOffice/program/soffice.com"),
            Path.home() / "tools" / "LibreOffice" / "program" / "soffice.com",
        ]
        for cand in candidates:
            if cand.is_file():
                return cand.resolve()

        for exe_name in ("soffice", "soffice.exe"):
            found = shutil.which(exe_name)
            if found:
                found_path = Path(found).resolve()
                sibling_com = found_path.with_name("soffice.com")
                if sibling_com.is_file():
                    return sibling_com
                return found_path
        return None

    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return Path(found).resolve()

    mac_default = Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    if mac_default.is_file():
        return mac_default
    return None


def find_pdftoppm() -> Path | None:
    """Locate Poppler pdftoppm binary."""
    env_override = os.environ.get("MEMO_DOCX_PDFTOPPM")
    if env_override:
        p = Path(env_override)
        if p.is_file():
            return p.resolve()

    found = shutil.which("pdftoppm")
    if found:
        return Path(found).resolve()

    if sys.platform == "win32":
        search_roots = [Path.home() / "tools", Path("C:/Program Files"), Path("C:/Program Files (x86)")]
        for root in search_roots:
            if not root.is_dir():
                continue
            for cand in sorted(root.glob("poppler*/**/pdftoppm.exe")):
                if cand.is_file():
                    return cand.resolve()
    return None


def _atomic_copy_replace(src: Path, dst: Path) -> None:
    """Copy src into dst's directory and atomically os.replace, safe across drives."""
    dst.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".memo_render_", suffix=dst.suffix, dir=str(dst.parent))
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        shutil.copy2(src, tmp_path)
        os.replace(tmp_path, dst)
    finally:
        if tmp_path.exists():
            tmp_path.unlink(missing_ok=True)


def _render_via_libreoffice(docx_path: Path, pdf_path: Path, timeout_sec: int) -> str:
    soffice = find_soffice()
    if soffice is None:
        raise RuntimeError("LibreOffice (soffice) was not found on this machine.")

    profile_dir = Path(tempfile.mkdtemp(prefix="memo_lo_profile_"))
    tmp_out = Path(tempfile.mkdtemp(prefix="memo_lo_out_"))
    try:
        profile_uri = profile_dir.resolve().as_uri()
        cmd = [
            str(soffice),
            f"-env:UserInstallation={profile_uri}",
            "--headless",
            "--norestore",
            "--nolockcheck",
            "--convert-to",
            "pdf",
            "--outdir",
            str(tmp_out),
            str(docx_path.resolve()),
        ]
        proc = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            timeout=timeout_sec,
            check=False,
        )
        if proc.returncode != 0:
            raise RuntimeError(
                f"LibreOffice PDF conversion failed (exit {proc.returncode}): "
                f"{(proc.stderr or proc.stdout).strip()}"
            )

        expected = tmp_out / f"{docx_path.stem}.pdf"
        if not expected.is_file():
            pdfs = sorted(tmp_out.glob("*.pdf"))
            if not pdfs:
                raise RuntimeError(
                    f"LibreOffice produced no PDF in {tmp_out}: {(proc.stderr or proc.stdout).strip()}"
                )
            expected = pdfs[0]

        _atomic_copy_replace(expected, pdf_path)
    finally:
        shutil.rmtree(profile_dir, ignore_errors=True)
        shutil.rmtree(tmp_out, ignore_errors=True)
    return "libreoffice"


def _can_use_word_com() -> bool:
    if sys.platform != "win32":
        return False
    return importlib.util.find_spec("win32com.client") is not None


def _render_via_word_com(docx_path: Path, pdf_path: Path) -> str:
    if sys.platform != "win32":
        raise RuntimeError("word-com renderer is only supported on Windows.")
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError("pywin32 is required for word-com rendering.") from exc

    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".memo_word_", suffix=".pdf", dir=str(pdf_path.parent))
    os.close(fd)
    tmp_pdf = Path(tmp_name)

    word = None
    doc = None
    pythoncom.CoInitialize()
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(
            str(docx_path.resolve()),
            ConfirmConversions=False,
            ReadOnly=True,
            AddToRecentFiles=False,
        )
        doc.Fields.Update()
        doc.ExportAsFixedFormat(
            OutputFileName=str(tmp_pdf.resolve()),
            ExportFormat=17,
            OpenAfterExport=False,
            OptimizeFor=0,
        )
        doc.Close(SaveChanges=False)
        doc = None
        os.replace(tmp_pdf, pdf_path)
    finally:
        if doc is not None:
            try:
                doc.Close(SaveChanges=False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        if tmp_pdf.exists():
            tmp_pdf.unlink(missing_ok=True)
        pythoncom.CoUninitialize()
    return "word-com"


def render_docx_to_pdf(
    docx_path: Path,
    pdf_path: Path,
    *,
    renderer: str = "auto",
    timeout_sec: int = 120,
) -> str:
    """Render a .docx to PDF using an isolated LibreOffice profile or isolated Word COM instance."""
    src = Path(docx_path)
    dst = Path(pdf_path)
    if not src.is_file():
        raise FileNotFoundError(f"Source .docx not found: {src}")
    if renderer not in ("auto", "libreoffice", "word-com"):
        raise ValueError(f"Unsupported renderer {renderer!r}. Expected 'auto', 'libreoffice', or 'word-com'.")

    if renderer == "libreoffice":
        return _render_via_libreoffice(src, dst, timeout_sec)
    if renderer == "word-com":
        return _render_via_word_com(src, dst)

    if find_soffice() is not None:
        return _render_via_libreoffice(src, dst, timeout_sec)
    if _can_use_word_com():
        return _render_via_word_com(src, dst)
    raise RuntimeError(
        "No PDF renderer available: LibreOffice (soffice) not found and Word COM is unavailable."
    )


def _page_sort_key(path: Path) -> tuple[int, str]:
    m = PAGE_NUM_RE.search(path.name)
    return (int(m.group(1)), path.name) if m else (0, path.name)


def render_pdf_to_pngs(pdf_path: Path, out_dir: Path, *, dpi: int = 150) -> list[Path]:
    """Rasterize PDF pages into zero-padded page-01.png, page-02.png, ... via pdftoppm."""
    src = Path(pdf_path)
    if not src.is_file():
        raise FileNotFoundError(f"PDF not found: {src}")
    if dpi <= 0:
        raise ValueError(f"dpi must be positive, got {dpi}")

    pdftoppm = find_pdftoppm()
    if pdftoppm is None:
        raise RuntimeError("Poppler pdftoppm was not found on PATH or standard install directories.")

    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    tmp_dir = Path(tempfile.mkdtemp(prefix="memo_ppm_"))
    try:
        prefix = tmp_dir / "page"
        proc = subprocess.run(
            [str(pdftoppm), "-png", "-r", str(dpi), str(src.resolve()), str(prefix)],
            capture_output=True,
            text=True,
            check=False,
        )
        if proc.returncode != 0:
            raise RuntimeError(
                f"pdftoppm failed (exit {proc.returncode}): {(proc.stderr or proc.stdout).strip()}"
            )

        raw_pngs = sorted(tmp_dir.glob("page-*.png"), key=_page_sort_key)
        for stale in out_dir.glob("page-*.png"):
            stale.unlink(missing_ok=True)

        outputs: list[Path] = []
        width = max(2, len(str(len(raw_pngs))))
        for idx, raw_png in enumerate(raw_pngs, start=1):
            dest = out_dir / f"page-{idx:0{width}d}.png"
            _atomic_copy_replace(raw_png, dest)
            outputs.append(dest)
        return outputs
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def inspect_rendered_pages(
    page_pngs: Sequence[Path],
    contract: StyleContract,
) -> tuple[list[str], list[int]]:
    """Detect blank pages and outer left/right margin overflow on rasterized page PNGs."""
    margin_warnings: list[str] = []
    blank_pages: list[int] = []
    pg = contract.page

    for page_num, png_path in enumerate(page_pngs, start=1):
        with Image.open(png_path) as raw_img:
            if raw_img.mode in ("RGBA", "LA") or "transparency" in raw_img.info:
                rgba = raw_img.convert("RGBA")
                white_bg = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
                gray = Image.alpha_composite(white_bg, rgba).convert("L")
            else:
                gray = raw_img.convert("L")
            w, h = gray.size
            total_pixels = w * h
            if total_pixels == 0:
                blank_pages.append(page_num)
                continue

            y_start = int(h * (pg.top_margin_cm / pg.height_cm))
            y_end = h - int(h * (pg.bottom_margin_cm / pg.height_cm))
            body_band = gray.crop((0, y_start, w, y_end)) if y_end > y_start else gray
            body_pixels = max(body_band.size[0] * body_band.size[1], 1)
            body_ink = sum(body_band.histogram()[:BLANK_DARK_PIXEL_LIMIT])
            if (body_ink / body_pixels) < BLANK_INK_RATIO_THRESHOLD:
                blank_pages.append(page_num)
                continue

            left_w = int(w * (pg.left_margin_cm / pg.width_cm) * MARGIN_OUTER_FRACTION)
            right_w = int(w * (pg.right_margin_cm / pg.width_cm) * MARGIN_OUTER_FRACTION)

            if y_end <= y_start:
                continue

            if left_w > 0:
                left_strip = gray.crop((0, y_start, left_w, y_end))
                dark_left = sum(left_strip.histogram()[:MARGIN_DARK_PIXEL_LIMIT])
                if dark_left >= MARGIN_MIN_DARK_PIXELS:
                    margin_warnings.append(
                        f"Page {page_num}: left margin overflow ({dark_left} dark pixels in outer {int(MARGIN_OUTER_FRACTION * 100)}% strip)."
                    )

            if right_w > 0:
                right_strip = gray.crop((w - right_w, y_start, w, y_end))
                dark_right = sum(right_strip.histogram()[:MARGIN_DARK_PIXEL_LIMIT])
                if dark_right >= MARGIN_MIN_DARK_PIXELS:
                    margin_warnings.append(
                        f"Page {page_num}: right margin overflow ({dark_right} dark pixels in outer {int(MARGIN_OUTER_FRACTION * 100)}% strip)."
                    )

    return margin_warnings, blank_pages


def render_and_inspect(
    docx_path: Path,
    out_dir: Path,
    contract: StyleContract,
    *,
    renderer: str = "auto",
    dpi: int = 150,
) -> RenderReport:
    """Render docx_path to PDF and PNGs, then run blank-page and margin overflow inspection."""
    src = Path(docx_path)
    target_dir = Path(out_dir)
    target_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = target_dir / f"{src.stem}.pdf"

    used_renderer = render_docx_to_pdf(src, pdf_path, renderer=renderer)
    page_pngs = render_pdf_to_pngs(pdf_path, target_dir, dpi=dpi)
    margin_warnings, blank_pages = inspect_rendered_pages(page_pngs, contract)

    return RenderReport(
        docx_path=str(src),
        pdf_path=str(pdf_path),
        renderer=used_renderer,
        page_count=len(page_pngs),
        page_pngs=[str(p) for p in page_pngs],
        margin_warnings=margin_warnings,
        blank_pages=blank_pages,
    )


def _load_banner_font(size: int) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = (
        "arialbd.ttf",
        "arial.ttf",
        "DejaVuSans-Bold.ttf",
        "LiberationSans-Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
    )
    for name in candidates:
        try:
            return ImageFont.truetype(name, size=size)
        except OSError:
            continue
    return ImageFont.load_default()


def _fit_page_card(img: Image.Image | None, size: tuple[int, int], placeholder_label: str) -> Image.Image:
    card = Image.new("RGB", size, (255, 255, 255))
    if img is None:
        draw = ImageDraw.Draw(card)
        font = _load_banner_font(20)
        bbox = draw.textbbox((0, 0), placeholder_label, font=font)
        tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
        draw.text(
            ((size[0] - tw) // 2, (size[1] - th) // 2),
            placeholder_label,
            fill=(148, 163, 184),
            font=font,
        )
        return card

    rgb = img.convert("RGB")
    if rgb.size == size:
        return rgb
    offset_x = max((size[0] - rgb.size[0]) // 2, 0)
    card.paste(rgb, (offset_x, 0))
    return card


def _compose_side_by_side(
    before_card: Image.Image,
    after_card: Image.Image,
    page_num: int,
    diff_ratio: float,
) -> Image.Image:
    card_w, card_h = before_card.size
    pad = 24
    gap = 28
    banner_h = 44
    canvas_w = pad + card_w + gap + card_w + pad
    canvas_h = pad + banner_h + card_h + pad

    canvas = Image.new("RGB", (canvas_w, canvas_h), (245, 246, 248))
    draw = ImageDraw.Draw(canvas)
    font = _load_banner_font(18)

    left_x = pad
    right_x = pad + card_w + gap
    card_y = pad + banner_h

    draw.rectangle([left_x, pad, left_x + card_w - 1, card_y - 1], fill=(31, 41, 55))
    draw.rectangle([right_x, pad, right_x + card_w - 1, card_y - 1], fill=(0, 0, 0))

    left_label = f"BEFORE (Raw / Baseline) - Page {page_num}"
    right_label = f"AFTER (memo-docx) - Page {page_num}  [diff {diff_ratio:.2%}]"

    for bx, label in ((left_x, left_label), (right_x, right_label)):
        bbox = draw.textbbox((0, 0), label, font=font)
        th = bbox[3] - bbox[1]
        draw.text((bx + 14, pad + (banner_h - th) // 2 - 1), label, fill=(255, 255, 255), font=font)

    canvas.paste(before_card, (left_x, card_y))
    canvas.paste(after_card, (right_x, card_y))

    border_color = (203, 213, 225)
    draw.rectangle([left_x - 1, pad - 1, left_x + card_w, card_y + card_h], outline=border_color, width=1)
    draw.rectangle([right_x - 1, pad - 1, right_x + card_w, card_y + card_h], outline=border_color, width=1)

    mid_x = pad + card_w + gap // 2
    draw.line([(mid_x, pad), (mid_x, card_y + card_h)], fill=border_color, width=2)
    return canvas


def _normalized_pixel_diff_ratio(before_card: Image.Image, after_card: Image.Image) -> float:
    g_before = before_card.convert("L")
    g_after = after_card.convert("L")
    diff = ImageChops.difference(g_before, g_after)
    w, h = diff.size
    if w * h == 0:
        return 0.0
    total_abs = sum(val * count for val, count in enumerate(diff.histogram()))
    return round(total_abs / (255.0 * w * h), 6)


def make_before_after_diff(
    before_docx: Path,
    after_docx: Path,
    out_dir: Path,
    contract: StyleContract,
    *,
    renderer: str = "auto",
    dpi: int = 150,
    max_pages: int = 4,
) -> VisualDiffReport:
    """Render before and after .docx files and generate side-by-side visual comparison PNGs."""
    out_root = Path(out_dir)
    before_dir = out_root / "before"
    after_dir = out_root / "after"
    out_root.mkdir(parents=True, exist_ok=True)

    before_report = render_and_inspect(before_docx, before_dir, contract, renderer=renderer, dpi=dpi)
    after_report = render_and_inspect(after_docx, after_dir, contract, renderer=renderer, dpi=dpi)

    before_pngs = [Path(p) for p in before_report.page_pngs]
    after_pngs = [Path(p) for p in after_report.page_pngs]
    n_compare = min(max(len(before_pngs), len(after_pngs)), max(max_pages, 0))

    for stale in out_root.glob("compare-page-*.png"):
        stale.unlink(missing_ok=True)

    side_by_side_pngs: list[str] = []
    per_page_diff_ratio: list[float] = []

    for idx in range(1, n_compare + 1):
        b_img = Image.open(before_pngs[idx - 1]) if idx <= len(before_pngs) else None
        a_img = Image.open(after_pngs[idx - 1]) if idx <= len(after_pngs) else None
        try:
            sizes = [im.size for im in (b_img, a_img) if im is not None]
            card_w = max(s[0] for s in sizes)
            card_h = max(s[1] for s in sizes)

            before_card = _fit_page_card(b_img, (card_w, card_h), f"(No BEFORE page {idx})")
            after_card = _fit_page_card(a_img, (card_w, card_h), f"(No AFTER page {idx})")

            diff_ratio = _normalized_pixel_diff_ratio(before_card, after_card)
            composite = _compose_side_by_side(before_card, after_card, idx, diff_ratio)

            out_png = out_root / f"compare-page-{idx:02d}.png"
            composite.save(out_png, format="PNG")
            side_by_side_pngs.append(str(out_png))
            per_page_diff_ratio.append(diff_ratio)
        finally:
            if b_img is not None:
                b_img.close()
            if a_img is not None:
                a_img.close()

    return VisualDiffReport(
        before_docx=str(before_docx),
        after_docx=str(after_docx),
        before_pages=before_report.page_count,
        after_pages=after_report.page_count,
        side_by_side_pngs=side_by_side_pngs,
        per_page_diff_ratio=per_page_diff_ratio,
    )
