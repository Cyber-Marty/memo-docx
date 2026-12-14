from __future__ import annotations

import html
from pathlib import Path

from lxml import etree

REPO_ROOT = Path(__file__).resolve().parent.parent
UI_DIR = REPO_ROOT / "docs" / "ui"

FONT_SANS = (
    "-apple-system, BlinkMacSystemFont, 'Segoe UI', 'PingFang SC', "
    "'Microsoft YaHei', 'Noto Sans CJK SC', Helvetica, Arial, sans-serif"
)
FONT_MONO_EN = (
    "ui-monospace, SFMono-Regular, 'SF Mono', Menlo, Consolas, "
    "'Liberation Mono', monospace"
)
FONT_MONO_CJK = (
    "ui-monospace, SFMono-Regular, 'SF Mono', Menlo, Consolas, "
    "'Liberation Mono', 'PingFang SC', 'Microsoft YaHei', 'Noto Sans CJK SC', sans-serif"
)
FONT_SERIF = "'Times New Roman', Georgia, 'Songti SC', SimSun, serif"

THEMES = {
    "dark": {
        "bg": "#0D1117",
        "card": "#161B22",
        "card_alt": "#1C2129",
        "insp_bg": "#11161D",
        "row_bg": "#181E27",
        "border": "#30363D",
        "border_subtle": "#262C36",
        "text": "#F0F6FC",
        "muted": "#8B949E",
        "sub": "#C9D1D9",
        "accent": "#58A6FF",
        "accent_bg": "#12233A",
        "accent_border": "#1F6FEB",
        "green": "#3FB950",
        "green_bg": "#122D1F",
        "green_border": "#238636",
        "red": "#F85149",
        "red_bg": "#34181B",
        "purple": "#BC8CFF",
        "purple_bg": "#251B38",
        "amber": "#D29922",
        "amber_bg": "#2E2311",
        "chip_bg": "#0D1117",
    },
    "light": {
        "bg": "#FFFFFF",
        "card": "#F6F8FA",
        "card_alt": "#EFF3F8",
        "insp_bg": "#FFFFFF",
        "row_bg": "#F6F8FA",
        "border": "#D0D7DE",
        "border_subtle": "#DCE2E9",
        "text": "#1F2328",
        "muted": "#59636E",
        "sub": "#32383F",
        "accent": "#0969DA",
        "accent_bg": "#DDF4FF",
        "accent_border": "#54AEFF",
        "green": "#1A7F37",
        "green_bg": "#DAFBE1",
        "green_border": "#4AC26B",
        "red": "#CF222E",
        "red_bg": "#FFEBE9",
        "purple": "#8250DF",
        "purple_bg": "#FBEFFF",
        "amber": "#9A6700",
        "amber_bg": "#FFF8C5",
        "chip_bg": "#FFFFFF",
    },
}


def _esc(text: str) -> str:
    return html.escape(text, quote=True)


def _validate_and_write(path: Path, svg_text: str) -> None:
    etree.fromstring(svg_text.encode("utf-8"))
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(svg_text, encoding="utf-8")


def build_hero_svg(lang: str, mode: str) -> str:
    t = THEMES[mode]
    f_mono = FONT_MONO_EN if lang == "en" else FONT_MONO_CJK
    ls_eye = "0.5" if lang == "en" else "0"
    sz_eye = "11" if lang == "en" else "11.5"

    if lang == "en":
        eyebrow = "DETERMINISTIC WORD (.DOCX) COMPILER  ·  LOSSLESS OOXML REMEDIATOR"
        sub_l1 = "LaTeX typography, Cambria OMML math, and SHA-256 locked CSV binding,"
        sub_l2 = "with native Word Tracked Changes and zero lost reviewer comments."
        meta_line = "CLI  ·  Python SDK  ·  11+ Harnesses via Self-Healing Skill (< 24 KB)"
        pills = ["Cambria OMML", "Word --redline", "SHA-256 CSV", "0 Comment Loss"]
        insp_title = "LIVE OOXML GATE  ·  PASSED 15/15"
        rows = [
            ("Title + Outline H1-H3", "Nav Pane clean", t["green"]),
            ("LaTeX & **bold** -> Word", "Currency safe", t["green"]),
            ("CSV [sha256:41f9..]", "0 hand-copied digits", t["accent"]),
            ("comments.xml + --redline", "106 reviewable edits", t["purple"]),
        ]
    else:
        eyebrow = "确定性 WORD (.DOCX) 编译器  ·  无损 OOXML 原地重构引擎"
        sub_l1 = "LaTeX 级学术排版规范、中西文字体自动分离与 SHA-256 锁定的 CSV 零手抄直连，"
        sub_l2 = "零折损融入日常依赖批注与修订红线的 Microsoft Word 及 WPS 协作流。"
        meta_line = "CLI  ·  Python SDK  ·  11+ 主流智能体自愈式技能包 (< 24 KB)"
        pills = ["原生 OMML 公式", "Word 修订红线", "中西文双栈字体", "批注零丢失"]
        insp_title = "实时 OOXML 门禁  ·  15/15 全绿通过"
        rows = [
            ("Title + 真分级大纲", "导航窗格零污染", t["green"]),
            ("裸公式与 **粗体** 修复", "金额与星号零误伤", t["green"]),
            ("CSV [sha256:41f9..]", "杜绝手抄数字幻觉", t["accent"]),
            ("comments.xml + 修订留痕", "106 处可审阅红线", t["purple"]),
        ]

    pill_svg = []
    px = 36
    for ptxt in pills:
        pw = 124 if lang == "en" else 124
        pill_svg.append(
            f'<rect x="{px}" y="176" width="{pw}" height="28" rx="14" fill="{t["accent_bg"]}" stroke="{t["accent_border"]}" stroke-width="1"/>'
            f'<text x="{px + pw // 2}" y="194" text-anchor="middle" font-family="{FONT_SANS}" font-size="12" font-weight="600" fill="{t["accent"]}">{_esc(ptxt)}</text>'
        )
        px += pw + 10

    row_svg = []
    ry = 63
    for left_lbl, right_lbl, badge_col in rows:
        row_svg.append(
            f'<rect x="612" y="{ry}" width="314" height="31" rx="7" fill="{t["row_bg"]}" stroke="{t["border_subtle"]}" stroke-width="1"/>'
            f'<circle cx="626" cy="{ry + 15.5}" r="4.5" fill="{badge_col}"/>'
            f'<text x="638" y="{ry + 20}" font-family="{f_mono}" font-size="11.8" font-weight="600" fill="{t["text"]}">{_esc(left_lbl)}</text>'
            f'<text x="914" y="{ry + 20}" text-anchor="end" font-family="{FONT_SANS}" font-size="11.5" font-weight="600" fill="{badge_col}">{_esc(right_lbl)}</text>'
        )
        ry += 36

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 960 226" width="960" height="226" role="img" aria-label="memo-docx hero banner">
  <defs>
    <linearGradient id="heroGrad" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="{t["card"]}"/>
      <stop offset="100%" stop-color="{t["card_alt"]}"/>
    </linearGradient>
    <linearGradient id="iconGrad" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="#1D4ED8"/>
      <stop offset="100%" stop-color="#0284C7"/>
    </linearGradient>
  </defs>
  <rect x="1" y="1" width="958" height="224" rx="18" fill="url(#heroGrad)" stroke="{t["border"]}" stroke-width="1.5"/>

  <rect x="36" y="30" width="56" height="56" rx="15" fill="url(#iconGrad)"/>
  <path d="M51 41 h17 l9 9 v23 a3 3 0 0 1 -3 3 h-23 a3 3 0 0 1 -3 -3 v-29 a3 3 0 0 1 3 -3 z" fill="#FFFFFF" fill-opacity="0.16" stroke="#FFFFFF" stroke-width="2" stroke-linejoin="round"/>
  <path d="M68 41 v9 h9" fill="none" stroke="#FFFFFF" stroke-width="2" stroke-linejoin="round"/>
  <text x="62.5" y="69" text-anchor="middle" font-family="{FONT_SERIF}" font-size="21" font-weight="700" fill="#FFFFFF">∑</text>
  <circle cx="83" cy="77" r="6.5" fill="#10B981" stroke="{t["card"]}" stroke-width="1.8"/>

  <text x="106" y="48" font-family="{f_mono}" font-size="{sz_eye}" font-weight="700" letter-spacing="{ls_eye}" fill="{t["accent"]}">{_esc(eyebrow)}</text>
  <text x="106" y="83" font-family="{FONT_SANS}" font-size="35" font-weight="800" letter-spacing="-0.6" fill="{t["text"]}">memo-docx</text>
  <text x="36" y="116" font-family="{FONT_SANS}" font-size="14" font-weight="500" fill="{t["sub"]}">{_esc(sub_l1)}</text>
  <text x="36" y="137" font-family="{FONT_SANS}" font-size="14" font-weight="500" fill="{t["sub"]}">{_esc(sub_l2)}</text>
  <text x="36" y="160" font-family="{f_mono}" font-size="11.8" fill="{t["muted"]}">{_esc(meta_line)}</text>

  {"".join(pill_svg)}

  <rect x="596" y="17" width="344" height="192" rx="13" fill="{t["insp_bg"]}" stroke="{t["border"]}" stroke-width="1.2"/>
  <circle cx="617" cy="38" r="5" fill="{t["green"]}"/>
  <text x="630" y="42" font-family="{f_mono}" font-size="11.8" font-weight="700" fill="{t["green"]}">{_esc(insp_title)}</text>
  <line x1="612" y1="53" x2="926" y2="53" stroke="{t["border_subtle"]}" stroke-width="1"/>
  {"".join(row_svg)}
</svg>
"""


def _agent_icon_svg(kind: str, cx: int, cy: int, color: str) -> str:
    if kind == "claude":
        rays = [
            (0, -10.5, 0, -3.2),
            (4.8, -9.2, 1.5, -2.9),
            (8.8, -5.5, 2.7, -1.7),
            (10.2, 0.4, 3.1, 0.1),
            (8.2, 6.2, 2.5, 1.9),
            (3.6, 9.8, 1.1, 3.0),
            (-2.8, 9.9, -0.9, 3.0),
            (-8.0, 6.6, -2.4, 2.0),
            (-10.3, 0.6, -3.1, 0.2),
            (-7.8, -6.8, -2.3, -2.0),
            (-3.2, -9.8, -1.0, -3.0),
        ]
        lines = "".join(
            f'<line x1="{cx + x0:.1f}" y1="{cy + y0:.1f}" x2="{cx + x1:.1f}" y2="{cy + y1:.1f}"/>'
            for x0, y0, x1, y1 in rays
        )
        return (
            f'<g stroke="{color}" stroke-width="2.1" stroke-linecap="round">{lines}</g>'
            f'<circle cx="{cx}" cy="{cy}" r="2.7" fill="{color}"/>'
        )
    if kind == "codex":
        loops = "".join(
            f'<rect x="{cx - 4.2:.1f}" y="{cy - 9.8:.1f}" width="8.4" height="11.2" rx="4.2" '
            f'fill="none" stroke="{color}" stroke-width="1.65" transform="rotate({ang} {cx} {cy})"/>'
            for ang in (0, 60, 120, 180, 240, 300)
        )
        return f"<g>{loops}</g>"
    if kind == "cursor":
        return (
            f'<polygon points="{cx},{cy - 10.5} {cx + 9.2},{cy - 5.2} {cx},{cy + 0.2} {cx - 9.2},{cy - 5.2}" fill="{color}" fill-opacity="0.95"/>'
            f'<polygon points="{cx - 9.2},{cy - 5.2} {cx},{cy + 0.2} {cx},{cy + 10.5} {cx - 9.2},{cy + 5.2}" fill="{color}" fill-opacity="0.58"/>'
            f'<polygon points="{cx},{cy + 0.2} {cx + 9.2},{cy - 5.2} {cx + 9.2},{cy + 5.2} {cx},{cy + 10.5}" fill="{color}" fill-opacity="0.30"/>'
            f'<polygon points="{cx},{cy - 10.5} {cx + 9.2},{cy - 5.2} {cx + 9.2},{cy + 5.2} {cx},{cy + 10.5} {cx - 9.2},{cy + 5.2} {cx - 9.2},{cy - 5.2}" fill="none" stroke="{color}" stroke-width="1.4" stroke-linejoin="round"/>'
        )
    if kind == "gemini":
        return (
            f'<path d="M{cx} {cy - 10.5} C{cx + 1.2} {cy - 3.2} {cx + 3.2} {cy - 1.2} {cx + 10.5} {cy} '
            f'C{cx + 3.2} {cy + 1.2} {cx + 1.2} {cy + 3.2} {cx} {cy + 10.5} '
            f'C{cx - 1.2} {cy + 3.2} {cx - 3.2} {cy + 1.2} {cx - 10.5} {cy} '
            f'C{cx - 3.2} {cy - 1.2} {cx - 1.2} {cy - 3.2} {cx} {cy - 10.5} Z" fill="{color}"/>'
        )
    if kind == "copilot":
        return (
            f'<path d="M{cx - 7.5} {cy - 1.5} C{cx - 7.5} {cy - 8.5} {cx + 7.5} {cy - 8.5} {cx + 7.5} {cy - 1.5}" fill="none" stroke="{color}" stroke-width="2" stroke-linecap="round"/>'
            f'<rect x="{cx - 9.5}" y="{cy - 2}" width="19" height="9.5" rx="4.5" fill="none" stroke="{color}" stroke-width="1.9"/>'
            f'<rect x="{cx - 5.2}" y="{cy + 0.3}" width="3.2" height="4.8" rx="1.5" fill="{color}"/>'
            f'<rect x="{cx + 2.0}" y="{cy + 0.3}" width="3.2" height="4.8" rx="1.5" fill="{color}"/>'
        )
    if kind == "windsurf":
        return (
            f'<path d="M{cx - 9.5} {cy - 4.5} C{cx - 6} {cy + 5.5} {cx - 3.2} {cy + 5.5} {cx - 0.5} {cy - 2.2} '
            f'C{cx + 2.2} {cy + 5.5} {cx + 5.2} {cy + 5.5} {cx + 9.2} {cy - 5.5}" fill="none" stroke="{color}" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/>'
            f'<path d="M{cx - 7.2} {cy + 7.2} Q{cx} {cy + 4.2} {cx + 7.8} {cy + 7.2}" fill="none" stroke="{color}" stroke-width="1.7" stroke-linecap="round" stroke-opacity="0.7"/>'
        )
    if kind == "cline":
        return (
            f'<rect x="{cx - 8.5}" y="{cy - 5.5}" width="17" height="13" rx="4.5" fill="none" stroke="{color}" stroke-width="2"/>'
            f'<line x1="{cx}" y1="{cy - 10}" x2="{cx}" y2="{cy - 5.5}" stroke="{color}" stroke-width="2" stroke-linecap="round"/>'
            f'<circle cx="{cx}" cy="{cy - 10.2}" r="1.5" fill="{color}"/>'
            f'<rect x="{cx - 4.8}" y="{cy - 0.8}" width="3.2" height="3.2" rx="1.2" fill="{color}"/>'
            f'<rect x="{cx + 1.6}" y="{cy - 0.8}" width="3.2" height="3.2" rx="1.2" fill="{color}"/>'
        )
    if kind == "roo":
        return (
            f'<path d="M{cx + 3.5} {cy - 10} L{cx + 6.2} {cy - 6.8} L{cx + 8.5} {cy - 9.2} L{cx + 7.6} {cy - 4.2} '
            f'C{cx + 9.2} {cy - 2} {cx + 7.8} {cy + 1.2} {cx + 4.5} {cy + 2.2} L{cx + 6.5} {cy + 8.8} L{cx + 1.5} {cy + 8.8} '
            f'L{cx - 0.5} {cy + 4.8} C{cx - 4.5} {cy + 6.2} {cx - 7.2} {cy + 8.2} {cx - 9.8} {cy + 8.8} '
            f'C{cx - 6.8} {cy + 5.2} {cx - 5.2} {cy + 1.5} {cx - 1.5} {cy - 1.5} '
            f'C{cx + 0.5} {cy - 3.2} {cx + 1.8} {cy - 6.2} {cx + 3.5} {cy - 10} Z" fill="{color}"/>'
        )
    if kind == "opencode":
        return (
            f'<rect x="{cx - 8.8}" y="{cy - 8.2}" width="17.6" height="16.4" rx="4" fill="none" stroke="{color}" stroke-width="2"/>'
            f'<path d="M{cx - 4.5} {cy - 3} L{cx - 0.5} {cy + 0.5} L{cx - 4.5} {cy + 4} M{cx + 1.2} {cy + 4} H{cx + 5.2}" '
            f'fill="none" stroke="{color}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>'
        )
    if kind == "hermes":
        return (
            f'<path d="M{cx} {cy - 9.5} V{cy + 9.5}" stroke="{color}" stroke-width="2" stroke-linecap="round"/>'
            f'<path d="M{cx - 1.5} {cy - 3.5} C{cx - 6.5} {cy - 8.5} {cx - 10} {cy - 5} {cx - 8.5} {cy - 1} '
            f'C{cx - 6.5} {cy + 1} {cx - 3.5} {cy + 0.5} {cx - 1.5} {cy + 1.5} Z" fill="{color}"/>'
            f'<path d="M{cx + 1.5} {cy - 3.5} C{cx + 6.5} {cy - 8.5} {cx + 10} {cy - 5} {cx + 8.5} {cy - 1} '
            f'C{cx + 6.5} {cy + 1} {cx + 3.5} {cy + 0.5} {cx + 1.5} {cy + 1.5} Z" fill="{color}"/>'
            f'<circle cx="{cx}" cy="{cy - 9.5}" r="1.8" fill="{color}"/>'
        )
    if kind == "auto":
        return (
            f'<circle cx="{cx}" cy="{cy}" r="8.8" fill="none" stroke="{color}" stroke-width="1.9" stroke-dasharray="4 2.5"/>'
            f'<path d="M{cx - 3.8} {cy + 0.3} L{cx - 1.0} {cy + 3.2} L{cx + 4.4} {cy - 2.8}" '
            f'fill="none" stroke="{color}" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"/>'
        )
    return (
        f'<circle cx="{cx}" cy="{cy - 5.5}" r="3.8" fill="none" stroke="{color}" stroke-width="1.8"/>'
        f'<circle cx="{cx - 5.2}" cy="{cy + 3.8}" r="3.8" fill="none" stroke="{color}" stroke-width="1.8"/>'
        f'<circle cx="{cx + 5.2}" cy="{cy + 3.8}" r="3.8" fill="none" stroke="{color}" stroke-width="1.8"/>'
        f'<circle cx="{cx}" cy="{cy + 0.8}" r="1.8" fill="{color}"/>'
    )


def build_agent_dock_svg(lang: str, mode: str) -> str:
    t = THEMES[mode]
    f_mono = FONT_MONO_EN if lang == "en" else FONT_MONO_CJK
    ls_hdr = "0.6" if lang == "en" else "0"
    cursor_col = "#F0F6FC" if mode == "dark" else "#1F2328"

    if lang == "en":
        hdr = "11 NATIVE AGENT & HARNESS TARGETS  +  ZERO-CONFIG AUTO-DETECTION"
        sub = "One self-healing SKILL.md (< 24 KB) with structured JSON recovery hints across every major coding agent"
        auto_name = "Auto-Detect All"
    else:
        hdr = "主流 AI 编程智能体与 HARNESS 一键接入矩阵  ·  11 类目标与自动探测"
        sub = "同一套自愈式 SKILL.md (< 24 KB) 携带结构化 JSON 修复提示，原生适配全部主流编程智能体"
        auto_name = "一键自动探测安装"

    agents = [
        ("claude", "Claude Code", ".claude/skills", "#D97757", False),
        ("codex", "OpenAI Codex", ".codex/skills", "#10A37F", False),
        ("cursor", "Cursor", ".cursor/skills", cursor_col, False),
        ("gemini", "Gemini CLI", ".gemini/skills", "#4285F4", False),
        ("copilot", "GitHub Copilot", ".github/skills", "#0969DA" if mode == "light" else "#38BDF8", False),
        ("windsurf", "Windsurf", ".windsurf/skills", "#0D9488" if mode == "light" else "#14B8A6", False),
        ("cline", "Cline", ".cline/skills", "#D97706" if mode == "light" else "#F59E0B", False),
        ("roo", "Roo Code", ".roo/skills", "#E11D48" if mode == "light" else "#FB7185", False),
        ("opencode", "OpenCode", ".opencode/skills", "#9333EA" if mode == "light" else "#A855F7", False),
        ("hermes", "Hermes", ".hermes/skills", "#0284C7" if mode == "light" else "#38BDF8", False),
        ("agents", "Universal .agents", ".agents/skills", "#0891B2" if mode == "light" else "#22D3EE", False),
        ("auto", auto_name, "--target auto", t["green"], True),
    ]

    tiles = []
    start_x, start_y = 22, 60
    tile_w, tile_h = 221, 56
    gap_x, gap_y = 11, 10

    for idx, (kind, name, path_lbl, col, is_accent) in enumerate(agents):
        r = idx // 4
        c = idx % 4
        x = start_x + c * (tile_w + gap_x)
        y = start_y + r * (tile_h + gap_y)
        icx, icy = x + 26, y + 28
        bg_fill = t["green_bg"] if is_accent else t["chip_bg"]
        bdr_col = t["green_border"] if is_accent else t["border"]
        tiles.append(
            f'<rect x="{x}" y="{y}" width="{tile_w}" height="{tile_h}" rx="11" fill="{bg_fill}" stroke="{bdr_col}" stroke-width="1.1"/>'
            f'<circle cx="{icx}" cy="{icy}" r="16.5" fill="{col}" fill-opacity="0.14"/>'
            + _agent_icon_svg(kind, icx, icy, col)
            + f'<text x="{x + 51}" y="{y + 24}" font-family="{FONT_SANS}" font-size="13.5" font-weight="700" fill="{t["text"]}">{_esc(name)}</text>'
            + f'<text x="{x + 51}" y="{y + 42}" font-family="{FONT_MONO_EN}" font-size="11.5" fill="{col if is_accent else t["muted"]}">{_esc(path_lbl)}</text>'
        )

    return f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 960 266" width="960" height="266" role="img" aria-label="Supported AI agents and harnesses">
  <rect x="1" y="1" width="958" height="264" rx="16" fill="{t["card"]}" stroke="{t["border"]}" stroke-width="1.5"/>
  <text x="24" y="28" font-family="{f_mono}" font-size="11.5" font-weight="700" letter-spacing="{ls_hdr}" fill="{t["accent"]}">{_esc(hdr)}</text>
  <text x="24" y="47" font-family="{FONT_SANS}" font-size="13" fill="{t["muted"]}">{_esc(sub)}</text>
  {"".join(tiles)}
</svg>
"""


def build_bento_svg(lang: str, mode: str) -> str:
    t = THEMES[mode]
    f_mono = FONT_MONO_EN if lang == "en" else FONT_MONO_CJK
    ls_tag = "0.5" if lang == "en" else "0"

    if lang == "en":
        cards = [
            (
                "01 · IN-PLACE REMEDIATION & REDLINE",
                "Rescue Messy AI Word Drafts Losslessly",
                "Unpacks .docx OPC parts directly. Converts **bold** and $...$ math",
                "while preserving reviewer comments, media, and Tracked Changes.",
            ),
            (
                "02 · ZERO-HALLUCINATION DATA BINDING",
                "SHA-256 Locked CSV Tables & Metrics",
                "Binds inline metrics and content-weighted Booktabs tables from",
                "verified CSV artifacts so LLMs never transcribe digits by hand.",
            ),
            (
                "03 · CORPORATE BRAND & SURGICAL MODE",
                "Match Team Templates or Patch Surgically",
                "Extract Navy/Georgia brand contracts with extract-template, or",
                "run --surgical to fix pasted LLM math with zero layout drift.",
            ),
            (
                "04 · 15-RULE SCHEMATRON & SELF-HEALING JSON",
                "Verified XML + Actionable Agent Recovery Hints",
                "Blocks empty OMML slots, table overflow, stray Markdown, and",
                "returns structured JSON repair hints when an agent hits a gate.",
            ),
        ]
    else:
        cards = [
            (
                "01 · 既有文档无损重构与修订红线",
                "不丢一条批注，原地重构大模型混排草稿",
                "直接解包 OPC 归档，将残留 **粗体** 与裸 LaTeX 转为原生样式",
                "与可编辑公式，支持输出 Word / WPS 原生修订留痕红线。",
            ),
            (
                "02 · 零幻觉 CSV 数据绑定与防篡改",
                "SHA-256 哈希锁定的行内指标与国标三线表",
                "编译期直接从已核验 CSV 注入正文指标与自适应列宽三线表，",
                "彻底杜绝大模型手抄数字错位与重跑实验后的陈旧指标残留。",
            ),
            (
                "03 · 企业品牌色抽取与外科手术模式",
                "一键复刻企业母版，或 --surgical 零漂移修补",
                "支持从任意样张抽取非黑白品牌契约，或开启 --surgical 在不动",
                "原有页边距、深蓝表头与字体的前提下仅将公式与粗体转为红线。",
            ),
            (
                "04 · 15 项静态门禁与中西文双栈排版",
                "交付前拦截公式空白占位框、超宽表与伪标题",
                "自动分离中文宋体与西文 Times New Roman、启用中文标点避头尾",
                "与表图式本地化，并向智能体输出结构化 JSON 自愈修复指令。",
            ),
        ]

    positions = [(1, 1), (488, 1), (1, 185), (488, 185)]
    cw, ch = 471, 170
    out = [
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 960 356" width="960" height="356" role="img" aria-label="memo-docx bento capability grid">',
    ]

    for idx, ((x, y), (tag, title, l1, l2)) in enumerate(zip(positions, cards)):
        out.append(
            f'<rect x="{x}" y="{y}" width="{cw}" height="{ch}" rx="15" fill="{t["card"]}" stroke="{t["border"]}" stroke-width="1.3"/>'
            f'<text x="{x + 22}" y="{y + 27}" font-family="{f_mono}" font-size="11.5" font-weight="700" letter-spacing="{ls_tag}" fill="{t["accent"]}">{_esc(tag)}</text>'
            f'<text x="{x + 22}" y="{y + 52}" font-family="{FONT_SANS}" font-size="16.5" font-weight="700" fill="{t["text"]}">{_esc(title)}</text>'
            f'<text x="{x + 22}" y="{y + 75}" font-family="{FONT_SANS}" font-size="13" fill="{t["muted"]}">{_esc(l1)}</text>'
            f'<text x="{x + 22}" y="{y + 94}" font-family="{FONT_SANS}" font-size="13" fill="{t["muted"]}">{_esc(l2)}</text>'
        )

        wy = y + 112
        if idx == 0:
            out.append(
                f'<rect x="{x + 22}" y="{wy}" width="142" height="40" rx="8" fill="{t["red_bg"]}" stroke="{t["red"]}" stroke-opacity="0.5"/>'
                f'<text x="{x + 93}" y="{wy + 25}" text-anchor="middle" font-family="{FONT_MONO_EN}" font-size="12" text-decoration="line-through" fill="{t["red"]}">$P_{{99}} = \\tau_0$</text>'
                f'<text x="{x + 180}" y="{wy + 25}" text-anchor="middle" font-family="{FONT_MONO_EN}" font-size="14" font-weight="700" fill="{t["muted"]}">-&gt;</text>'
                f'<rect x="{x + 196}" y="{wy}" width="126" height="40" rx="8" fill="{t["green_bg"]}" stroke="{t["green_border"]}"/>'
                f'<text x="{x + 259}" y="{wy + 25}" text-anchor="middle" font-family="{FONT_SERIF}" font-style="italic" font-size="15.5" font-weight="700" fill="{t["green"]}">P₉₉(B) = τ₀</text>'
                f'<rect x="{x + 332}" y="{wy}" width="118" height="40" rx="8" fill="{t["purple_bg"]}" stroke="{t["purple"]}" stroke-opacity="0.5"/>'
                f'<text x="{x + 391}" y="{wy + 25}" text-anchor="middle" font-family="{FONT_MONO_EN}" font-size="11.5" font-weight="600" fill="{t["purple"]}">Comments ✓</text>'
            )
        elif idx == 1:
            out.append(
                f'<rect x="{x + 22}" y="{wy}" width="160" height="40" rx="8" fill="{t["chip_bg"]}" stroke="{t["border"]}"/>'
                f'<text x="{x + 102}" y="{wy + 25}" text-anchor="middle" font-family="{FONT_MONO_EN}" font-size="11.5" font-weight="600" fill="{t["sub"]}">regimes.csv [SHA256]</text>'
                f'<text x="{x + 198}" y="{wy + 25}" text-anchor="middle" font-family="{FONT_MONO_EN}" font-size="13" fill="{t["muted"]}">-&gt;</text>'
                f'<rect x="{x + 214}" y="{wy}" width="236" height="40" rx="8" fill="{t["accent_bg"]}" stroke="{t["accent_border"]}"/>'
                f'<text x="{x + 332}" y="{wy + 25}" text-anchor="middle" font-family="{FONT_MONO_EN}" font-size="12.5" font-weight="700" fill="{t["accent"]}">Sharpe 1.24 · DD -6.4%</text>'
            )
        elif idx == 2:
            out.append(
                f'<rect x="{x + 22}" y="{wy}" width="146" height="40" rx="8" fill="#1B365D"/>'
                f'<circle cx="{x + 40}" cy="{wy + 20}" r="6" fill="#93C5FD"/>'
                f'<text x="{x + 54}" y="{wy + 25}" font-family="{FONT_SERIF}" font-size="13" font-weight="700" fill="#FFFFFF">Navy #1B365D</text>'
                f'<rect x="{x + 178}" y="{wy}" width="136" height="40" rx="8" fill="{t["amber_bg"]}" stroke="{t["amber"]}" stroke-opacity="0.6"/>'
                f'<text x="{x + 246}" y="{wy + 25}" text-anchor="middle" font-family="{FONT_MONO_EN}" font-size="12" font-weight="700" fill="{t["amber"]}">--surgical</text>'
                f'<rect x="{x + 324}" y="{wy}" width="126" height="40" rx="8" fill="{t["chip_bg"]}" stroke="{t["border"]}"/>'
                f'<text x="{x + 387}" y="{wy + 25}" text-anchor="middle" font-family="{FONT_MONO_EN}" font-size="11.5" font-weight="600" fill="{t["green"]}">0 drift ✓</text>'
            )
        else:
            gates = ["OPC", "STYLE", "OMML", "TABLE", "JSON"]
            gx = x + 22
            for g in gates:
                out.append(
                    f'<rect x="{gx}" y="{wy}" width="80" height="40" rx="8" fill="{t["green_bg"]}" stroke="{t["green_border"]}"/>'
                    f'<text x="{gx + 40}" y="{wy + 25}" text-anchor="middle" font-family="{FONT_MONO_EN}" font-size="11.5" font-weight="700" fill="{t["green"]}">{g} ✓</text>'
                )
                gx += 87

    out.append("</svg>\n")
    return "\n".join(out)


def main() -> int:
    for lang in ("en", "zh"):
        for mode in ("dark", "light"):
            _validate_and_write(UI_DIR / f"hero-{lang}-{mode}.svg", build_hero_svg(lang, mode))
            _validate_and_write(UI_DIR / f"agent-dock-{lang}-{mode}.svg", build_agent_dock_svg(lang, mode))
            _validate_and_write(UI_DIR / f"bento-{lang}-{mode}.svg", build_bento_svg(lang, mode))
    print("GENERATED:", sorted(p.name for p in UI_DIR.glob("*.svg")))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
