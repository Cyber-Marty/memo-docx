from __future__ import annotations

import html
from dataclasses import dataclass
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


@dataclass(frozen=True)
class ThemePalette:
    mode: str
    fg: str
    sub: str
    accent: str
    red: str
    paper: str
    paper_bdr: str
    ring: str
    disc_bg: str
    mono_fg: str
    label_fg: str
    windsurf_fg: str
    shadow_op: str


@dataclass(frozen=True)
class BrandIcon:
    key: str
    label: str
    view_box: str
    size: float
    inner_svg: str
    fill_mode: str | None = None
    fill_rule: str | None = None


THEMES: dict[str, ThemePalette] = {
    "light": ThemePalette(
        mode="light",
        fg="#1F2328",
        sub="#59636E",
        accent="#0969DA",
        red="#CF222E",
        paper="#FAF9F6",
        paper_bdr="#D0D7DE",
        ring="#FFFFFF",
        disc_bg="#FAF8F5",
        mono_fg="#1F2328",
        label_fg="#656D76",
        windsurf_fg="#0D9488",
        shadow_op="0.14",
    ),
    "dark": ThemePalette(
        mode="dark",
        fg="#F0F6FC",
        sub="#8B949E",
        accent="#58A6FF",
        red="#F85149",
        paper="#161B22",
        paper_bdr="#30363D",
        ring="#0D1117",
        disc_bg="#1C2128",
        mono_fg="#E6EDF3",
        label_fg="#8B949E",
        windsurf_fg="#2DD4BF",
        shadow_op="0.55",
    ),
}

# MIT-licensed brand vectors embedded directly so this generator stays 100% self-contained.
BRAND_ICONS: dict[str, BrandIcon] = {
    "claude_code": BrandIcon(
        key="claude_code",
        label="Claude Code",
        view_box="0 0 24 24",
        size=25.0,
        inner_svg=(
            '<path clip-rule="evenodd" d="M20.998 10.949H24v3.102h-3v3.028h-1.487V20H18v-2.921h-1.487V20H15v-2.921H9V20H7.488v-2.921H6V20H4.487v-2.921H3V14.05H0V10.95h3V5h17.998v5.949zM6 10.949h1.488V8.102H6v2.847zm10.51 0H18V8.102h-1.49v2.847z" fill="#D97757" fill-rule="evenodd"/>'
        ),
    ),
    "codex": BrandIcon(
        key="codex",
        label="OpenAI Codex",
        view_box="0 0 30 30",
        size=28.0,
        inner_svg=(
            '<g id="cx_root" clip-path="url(#cx_clip0)">'
            '<path id="cx_path" d="M11.3298 4.18042C12.233 3.80881 13.2163 3.67455 14.186 3.79042C15.436 3.93417 16.5498 4.46542 17.5273 5.38417C17.5398 5.39667 17.5573 5.40542 17.5735 5.41042C17.5912 5.41476 17.6096 5.41476 17.6273 5.41042C18.8981 5.08224 20.2433 5.20369 21.4348 5.75417L21.4935 5.78167L21.6385 5.85292C22.8857 6.48505 23.8586 7.55169 24.3735 8.85167C24.6348 9.48917 24.7648 10.1529 24.7673 10.8454C24.7861 11.3604 24.7296 11.8754 24.5998 12.3742C24.5934 12.3993 24.5934 12.4257 24.6 12.4509C24.6066 12.476 24.6194 12.4991 24.6373 12.5179C25.3798 13.2767 25.8723 14.1804 26.116 15.2304C26.4773 17.0117 26.1073 18.6179 25.0073 20.0479L24.8373 20.2554C24.1087 21.0894 23.1525 21.6924 22.086 21.9904C22.0629 21.9972 22.0416 22.0093 22.0241 22.0258C22.0065 22.0423 21.993 22.0627 21.9848 22.0854C21.746 22.7742 21.506 23.3642 21.0598 23.9529C19.9348 25.4367 18.2823 26.2604 16.421 26.2504C14.9373 26.2429 13.6223 25.7004 12.4748 24.6229C12.4575 24.6068 12.4363 24.5955 12.4132 24.5902C12.3901 24.5849 12.3661 24.5859 12.3435 24.5929C11.8585 24.7492 11.3685 24.7717 10.8385 24.7654C9.99435 24.7586 9.16285 24.5594 8.40727 24.1829C7.61581 23.7907 6.92672 23.2193 6.39477 22.5142C6.20477 22.2617 6.01602 22.0242 5.87727 21.7429C5.68785 21.357 5.53308 20.955 5.41477 20.5417C5.16502 19.6012 5.159 18.6126 5.39727 17.6692C5.40511 17.6467 5.40767 17.6228 5.40477 17.5992C5.40049 17.576 5.38862 17.5549 5.37102 17.5392C4.79361 16.9547 4.35228 16.25 4.07852 15.4754C3.89646 14.9983 3.79058 14.4955 3.76477 13.9854C3.71936 13.3136 3.77882 12.6389 3.94102 11.9854C4.36227 10.5954 5.16852 9.50417 6.35727 8.71292C6.62227 8.53667 6.87352 8.39917 7.10852 8.30042C7.37727 8.18917 7.64602 8.09542 7.91602 8.01667C7.93532 8.01068 7.95283 8.00002 7.96701 7.98562C7.98118 7.97123 7.99158 7.95355 7.99727 7.93417C8.20229 7.19797 8.55484 6.51114 9.03352 5.91542C9.63694 5.14918 10.4278 4.55158 11.3298 4.18042ZM15.6823 17.3867C15.4791 17.3981 15.2881 17.4868 15.1483 17.6346C15.0085 17.7825 14.9306 17.9782 14.9306 18.1817C14.9306 18.3851 15.0085 18.5809 15.1483 18.7287C15.2881 18.8765 15.4791 18.9653 15.6823 18.9767H20.2273C20.3354 18.9827 20.4437 18.9667 20.5454 18.9295C20.6471 18.8922 20.7402 18.8347 20.8189 18.7603C20.8976 18.6858 20.9603 18.5961 21.0032 18.4967C21.046 18.3972 21.0681 18.29 21.0681 18.1817C21.0681 18.0733 21.046 17.9662 21.0032 17.8667C20.9603 17.7672 20.8976 17.6775 20.8189 17.6031C20.7402 17.5287 20.6471 17.4711 20.5454 17.4339C20.4437 17.3967 20.3354 17.3806 20.2273 17.3867H15.6823ZM10.5773 11.5379C10.4691 11.3617 10.2966 11.2345 10.0964 11.1832C9.89609 11.1319 9.68371 11.1605 9.50413 11.2629C9.32456 11.3654 9.19187 11.5337 9.13414 11.7322C9.0764 11.9307 9.09815 12.1439 9.19477 12.3267L10.7848 15.1067L9.20227 17.7767C9.149 17.8665 9.11396 17.966 9.09914 18.0694C9.08432 18.1729 9.09001 18.2782 9.1159 18.3794C9.14178 18.4806 9.18735 18.5757 9.25 18.6593C9.31264 18.743 9.39115 18.8134 9.48102 18.8667C9.57089 18.9199 9.67038 18.955 9.77379 18.9698C9.87721 18.9846 9.98253 18.9789 10.0837 18.953C10.185 18.9272 10.2801 18.8816 10.3637 18.8189C10.4473 18.7563 10.5178 18.6778 10.571 18.5879L12.3885 15.5192C12.4602 15.3983 12.4985 15.2605 12.4996 15.12C12.5007 14.9795 12.4645 14.8412 12.3948 14.7192L10.5773 11.5379Z" fill="url(#cx_paint0)"/>'
            '</g>'
            '<defs>'
            '<linearGradient id="cx_paint0" x1="14.9998" y1="3.75042" x2="14.9998" y2="26.2504" gradientUnits="userSpaceOnUse">'
            '<stop stop-color="#B1A7FF"/><stop offset="0.5" stop-color="#7A9DFF"/><stop offset="1" stop-color="#3941FF"/>'
            '</linearGradient>'
            '<clipPath id="cx_clip0"><rect width="30" height="30" fill="white"/></clipPath>'
            '</defs>'
        ),
    ),
    "cursor": BrandIcon(
        key="cursor",
        label="Cursor",
        view_box="0 0 24 24",
        size=24.0,
        fill_mode="mono",
        fill_rule="evenodd",
        inner_svg=(
            '<path d="M22.106 5.68L12.5.135a.998.998 0 00-.998 0L1.893 5.68a.84.84 0 00-.419.726v11.186c0 .3.16.577.42.727l9.607 5.547a.999.999 0 00.998 0l9.608-5.547a.84.84 0 00.42-.727V6.407a.84.84 0 00-.42-.726zm-.603 1.176L12.228 22.92c-.063.108-.228.064-.228-.061V12.34a.59.59 0 00-.295-.51l-9.11-5.26c-.107-.062-.063-.228.062-.228h18.55c.264 0 .428.286.296.514z"/>'
        ),
    ),
    "gemini": BrandIcon(
        key="gemini",
        label="Gemini CLI",
        view_box="0 0 24 24",
        size=24.0,
        inner_svg=(
            '<path d="M20.616 10.835a14.147 14.147 0 01-4.45-3.001 14.111 14.111 0 01-3.678-6.452.503.503 0 00-.975 0 14.134 14.134 0 01-3.679 6.452 14.155 14.155 0 01-4.45 3.001c-.65.28-1.318.505-2.002.678a.502.502 0 000 .975c.684.172 1.35.397 2.002.677a14.147 14.147 0 014.45 3.001 14.112 14.112 0 013.679 6.453.502.502 0 00.975 0c.172-.685.397-1.351.677-2.003a14.145 14.145 0 013.001-4.45 14.113 14.113 0 016.453-3.678.503.503 0 000-.975 13.245 13.245 0 01-2.003-.678z" fill="#3186FF"/>'
            '<path d="M20.616 10.835a14.147 14.147 0 01-4.45-3.001 14.111 14.111 0 01-3.678-6.452.503.503 0 00-.975 0 14.134 14.134 0 01-3.679 6.452 14.155 14.155 0 01-4.45 3.001c-.65.28-1.318.505-2.002.678a.502.502 0 000 .975c.684.172 1.35.397 2.002.677a14.147 14.147 0 014.45 3.001 14.112 14.112 0 013.679 6.453.502.502 0 00.975 0c.172-.685.397-1.351.677-2.003a14.145 14.145 0 013.001-4.45 14.113 14.113 0 016.453-3.678.503.503 0 000-.975 13.245 13.245 0 01-2.003-.678z" fill="url(#gm_grad_0)"/>'
            '<path d="M20.616 10.835a14.147 14.147 0 01-4.45-3.001 14.111 14.111 0 01-3.678-6.452.503.503 0 00-.975 0 14.134 14.134 0 01-3.679 6.452 14.155 14.155 0 01-4.45 3.001c-.65.28-1.318.505-2.002.678a.502.502 0 000 .975c.684.172 1.35.397 2.002.677a14.147 14.147 0 014.45 3.001 14.112 14.112 0 013.679 6.453.502.502 0 00.975 0c.172-.685.397-1.351.677-2.003a14.145 14.145 0 013.001-4.45 14.113 14.113 0 016.453-3.678.503.503 0 000-.975 13.245 13.245 0 01-2.003-.678z" fill="url(#gm_grad_1)"/>'
            '<path d="M20.616 10.835a14.147 14.147 0 01-4.45-3.001 14.111 14.111 0 01-3.678-6.452.503.503 0 00-.975 0 14.134 14.134 0 01-3.679 6.452 14.155 14.155 0 01-4.45 3.001c-.65.28-1.318.505-2.002.678a.502.502 0 000 .975c.684.172 1.35.397 2.002.677a14.147 14.147 0 014.45 3.001 14.112 14.112 0 013.679 6.453.502.502 0 00.975 0c.172-.685.397-1.351.677-2.003a14.145 14.145 0 013.001-4.45 14.113 14.113 0 016.453-3.678.503.503 0 000-.975 13.245 13.245 0 01-2.003-.678z" fill="url(#gm_grad_2)"/>'
            '<defs>'
            '<linearGradient gradientUnits="userSpaceOnUse" id="gm_grad_0" x1="7" x2="11" y1="15.5" y2="12"><stop stop-color="#08B962"/><stop offset="1" stop-color="#08B962" stop-opacity="0"/></linearGradient>'
            '<linearGradient gradientUnits="userSpaceOnUse" id="gm_grad_1" x1="8" x2="11.5" y1="5.5" y2="11"><stop stop-color="#F94543"/><stop offset="1" stop-color="#F94543" stop-opacity="0"/></linearGradient>'
            '<linearGradient gradientUnits="userSpaceOnUse" id="gm_grad_2" x1="3.5" x2="17.5" y1="13.5" y2="12"><stop stop-color="#FABC12"/><stop offset=".46" stop-color="#FABC12" stop-opacity="0"/></linearGradient>'
            '</defs>'
        ),
    ),
    "copilot": BrandIcon(
        key="copilot",
        label="GitHub Copilot",
        view_box="0 0 24 24",
        size=24.0,
        fill_mode="mono",
        fill_rule="evenodd",
        inner_svg=(
            '<path d="M19.245 5.364c1.322 1.36 1.877 3.216 2.11 5.817.622 0 1.2.135 1.592.654l.73.964c.21.278.323.61.323.955v2.62c0 .339-.173.669-.453.868C20.239 19.602 16.157 21.5 12 21.5c-4.6 0-9.205-2.583-11.547-4.258-.28-.2-.452-.53-.453-.868v-2.62c0-.345.113-.679.321-.956l.73-.963c.392-.517.974-.654 1.593-.654l.029-.297c.25-2.446.81-4.213 2.082-5.52 2.461-2.54 5.71-2.851 7.146-2.864h.198c1.436.013 4.685.323 7.146 2.864zm-7.244 4.328c-.284 0-.613.016-.962.05-.123.447-.305.85-.57 1.108-1.05 1.023-2.316 1.18-2.994 1.18-.638 0-1.306-.13-1.851-.464-.516.165-1.012.403-1.044.996a65.882 65.882 0 00-.063 2.884l-.002.48c-.002.563-.005 1.126-.013 1.69.002.326.204.63.51.765 2.482 1.102 4.83 1.657 6.99 1.657 2.156 0 4.504-.555 6.985-1.657a.854.854 0 00.51-.766c.03-1.682.006-3.372-.076-5.053-.031-.596-.528-.83-1.046-.996-.546.333-1.212.464-1.85.464-.677 0-1.942-.157-2.993-1.18-.266-.258-.447-.661-.57-1.108-.32-.032-.64-.049-.96-.05zm-2.525 4.013c.539 0 .976.426.976.95v1.753c0 .525-.437.95-.976.95a.964.964 0 01-.976-.95v-1.752c0-.525.437-.951.976-.951zm5 0c.539 0 .976.426.976.95v1.753c0 .525-.437.95-.976.95a.964.964 0 01-.976-.95v-1.752c0-.525.437-.951.976-.951zM7.635 5.087c-1.05.102-1.935.438-2.385.906-.975 1.037-.765 3.668-.21 4.224.405.394 1.17.657 1.995.657h.09c.649-.013 1.785-.176 2.73-1.11.435-.41.705-1.433.675-2.47-.03-.834-.27-1.52-.63-1.813-.39-.336-1.275-.482-2.265-.394zm6.465.394c-.36.292-.6.98-.63 1.813-.03 1.037.24 2.06.675 2.47.968.957 2.136 1.104 2.776 1.11h.044c.825 0 1.59-.263 1.995-.657.555-.556.765-3.187-.21-4.224-.45-.468-1.335-.804-2.385-.906-.99-.088-1.875.058-2.265.394zM12 7.615c-.24 0-.525.015-.84.044.03.16.045.336.06.526l-.001.159a2.94 2.94 0 01-.014.25c.225-.022.425-.027.612-.028h.366c.187 0 .387.006.612.028-.015-.146-.015-.277-.015-.409.015-.19.03-.365.06-.526a9.29 9.29 0 00-.84-.044z"/>'
        ),
    ),
    "windsurf": BrandIcon(
        key="windsurf",
        label="Windsurf",
        view_box="0 0 24 24",
        size=24.0,
        fill_mode="windsurf",
        fill_rule="evenodd",
        inner_svg=(
            '<path clip-rule="evenodd" d="M23.78 5.004h-.228a2.187 2.187 0 00-2.18 2.196v4.912c0 .98-.804 1.775-1.76 1.775a1.818 1.818 0 01-1.472-.773L13.168 5.95a2.197 2.197 0 00-1.81-.95c-1.134 0-2.154.972-2.154 2.173v4.94c0 .98-.797 1.775-1.76 1.775-.57 0-1.136-.289-1.472-.773L.408 5.098C.282 4.918 0 5.007 0 5.228v4.284c0 .216.066.426.188.604l5.475 7.889c.324.466.8.812 1.351.938 1.377.316 2.645-.754 2.645-2.117V11.89c0-.98.787-1.775 1.76-1.775h.002c.586 0 1.135.288 1.472.773l4.972 7.163a2.15 2.15 0 001.81.95c1.158 0 2.151-.973 2.151-2.173v-4.939c0-.98.787-1.775 1.76-1.775h.194c.122 0 .22-.1.22-.222V5.225a.221.221 0 00-.22-.222z"/>'
        ),
    ),
    "opencode_light": BrandIcon(
        key="opencode_light",
        label="OpenCode",
        view_box="0 0 300 300",
        size=22.0,
        inner_svg=(
            '<g transform="translate(30, 0)">'
            '<g clip-path="url(#oc_light_clip0)">'
            '<mask id="oc_light_mask0" style="mask-type:luminance" maskUnits="userSpaceOnUse" x="0" y="0" width="240" height="300">'
            '<path d="M240 0H0V300H240V0Z" fill="white"/>'
            '</mask>'
            '<g mask="url(#oc_light_mask0)">'
            '<path d="M180 240H60V120H180V240Z" fill="#CFCECD"/>'
            '<path d="M180 60H60V240H180V60ZM240 300H0V0H240V300Z" fill="#211E1E"/>'
            '</g></g></g>'
            '<defs><clipPath id="oc_light_clip0"><rect width="240" height="300" fill="white"/></clipPath></defs>'
        ),
    ),
    "opencode_dark": BrandIcon(
        key="opencode_dark",
        label="OpenCode",
        view_box="0 0 300 300",
        size=22.0,
        inner_svg=(
            '<g transform="translate(30, 0)">'
            '<g clip-path="url(#oc_dark_clip0)">'
            '<mask id="oc_dark_mask0" style="mask-type:luminance" maskUnits="userSpaceOnUse" x="0" y="0" width="240" height="300">'
            '<path d="M240 0H0V300H240V0Z" fill="white"/>'
            '</mask>'
            '<g mask="url(#oc_dark_mask0)">'
            '<path d="M180 240H60V120H180V240Z" fill="#4B4646"/>'
            '<path d="M180 60H60V240H180V60ZM240 300H0V0H240V300Z" fill="#F1ECEC"/>'
            '</g></g></g>'
            '<defs><clipPath id="oc_dark_clip0"><rect width="240" height="300" fill="white"/></clipPath></defs>'
        ),
    ),
}

DOCK_KEYS: dict[str, tuple[str, ...]] = {
    "light": ("claude_code", "codex", "cursor", "gemini", "copilot", "windsurf", "opencode_light"),
    "dark": ("claude_code", "codex", "cursor", "gemini", "copilot", "windsurf", "opencode_dark"),
}


def _esc(text: str) -> str:
    return html.escape(text, quote=True)


def _validate_and_write(path: Path, svg_text: str) -> None:
    root = etree.fromstring(svg_text.encode("utf-8"))
    ids = [el.get("id") for el in root.xpath(".//*[@id]")]
    if len(ids) != len(set(ids)):
        raise ValueError(f"Duplicate XML id attributes found in {path.name}: {ids}")
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(svg_text, encoding="utf-8")


def _render_brand_icon(icon: BrandIcon, cx: float, cy: float, theme: ThemePalette) -> str:
    vx, vy, vw, vh = (float(p) for p in icon.view_box.split())
    scale = min(icon.size / vw, icon.size / vh)
    tx = cx - (vx + vw / 2.0) * scale
    ty = cy - (vy + vh / 2.0) * scale

    attrs = [f'transform="translate({tx:.2f} {ty:.2f}) scale({scale:.4f})"']
    if icon.fill_mode == "mono":
        attrs.append(f'fill="{theme.mono_fg}"')
    elif icon.fill_mode == "windsurf":
        attrs.append(f'fill="{theme.windsurf_fg}"')
    if icon.fill_rule:
        attrs.append(f'fill-rule="{icon.fill_rule}"')

    return f'<g {" ".join(attrs)}>{icon.inner_svg}</g>'


def build_hero_svg(lang: str, mode: str) -> str:
    t = THEMES[mode]
    f_mono = FONT_MONO_EN if lang == "en" else FONT_MONO_CJK

    # Symmetrically centered horizontal lockup inside 640x112 canvas:
    # emblem_w (42) + gap (18) + wordmark_w (~247.2 at 44px 800w -1.6ls) = 307.2 -> half = 153.6
    w, h = 640, 112
    emblem_w, emblem_h = 42.0, 52.0
    gap = 18.0
    wordmark_w = 247.2
    lockup_x = (w - (emblem_w + gap + wordmark_w)) / 2.0
    emblem_y = 14.0
    fold = 13.0
    wm_x = lockup_x + emblem_w + gap
    line_x1 = lockup_x + 10.0
    line_x2 = lockup_x + emblem_w - 10.0
    line_x2_red = line_x2 - 5.0

    if lang == "en":
        subtitle = "DETERMINISTIC WORD COMPILER · LOSSLESS REDLINE ENGINE"
        sub_size = "11"
        sub_ls = "2.2"
        aria = "memo-docx hero header"
    else:
        subtitle = "确定性 WORD 编译器 · 无损修订红线引擎"
        sub_size = "11.5"
        sub_ls = "1.6"
        aria = "memo-docx 中文主标题"

    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w} {h}" width="{w}" height="{h}" '
        f'role="img" aria-label="{_esc(aria)}">\n'
        f'  <rect x="{lockup_x:.1f}" y="{emblem_y:.1f}" width="{emblem_w:.0f}" height="{emblem_h:.0f}" '
        f'rx="6" fill="{t.paper}" stroke="{t.paper_bdr}" stroke-width="1.8"/>\n'
        f'  <path d="M{lockup_x + emblem_w - fold:.1f} {emblem_y:.1f} v{fold:.0f} h{fold:.0f}" '
        f'fill="none" stroke="{t.paper_bdr}" stroke-width="1.8" stroke-linejoin="round"/>\n'
        f'  <line x1="{line_x1:.1f}" y1="35" x2="{line_x2:.1f}" y2="35" '
        f'stroke="{t.sub}" stroke-width="2.2" stroke-linecap="round"/>\n'
        f'  <line x1="{line_x1:.1f}" y1="44" x2="{line_x2_red:.1f}" y2="44" '
        f'stroke="{t.red}" stroke-width="2.2" stroke-linecap="round"/>\n'
        f'  <line x1="{line_x1:.1f}" y1="53" x2="{line_x2:.1f}" y2="53" '
        f'stroke="{t.accent}" stroke-width="2.4" stroke-linecap="round"/>\n'
        f'  <text x="{wm_x:.1f}" y="53" font-family="{FONT_SANS}" font-size="44" '
        f'font-weight="800" letter-spacing="-1.6" fill="{t.fg}">memo-docx</text>\n'
        f'  <text x="{w / 2:.1f}" y="94" text-anchor="middle" font-family="{f_mono}" '
        f'font-size="{sub_size}" font-weight="600" letter-spacing="{sub_ls}" '
        f'fill="{t.sub}">{_esc(subtitle)}</text>\n'
        f"</svg>\n"
    )


def build_works_with_svg(lang: str, mode: str) -> str:
    t = THEMES[mode]
    f_mono = FONT_MONO_EN if lang == "en" else FONT_MONO_CJK
    keys = DOCK_KEYS[mode]

    w, h = 640, 108
    r = 25.0
    step = 42.0
    total_discs = len(keys) + 1
    span = (total_discs - 1) * step + 2 * r
    start_x = (w - span) / 2.0 + r
    cy = 66.0

    discs: list[str] = []
    for idx, key in enumerate(keys):
        cx = start_x + idx * step
        icon = BRAND_ICONS[key]
        discs.append(
            f'<g filter="url(#discShadow)">'
            f'<circle cx="{cx:.1f}" cy="{cy:.0f}" r="{r:.0f}" fill="{t.disc_bg}" stroke="{t.ring}" stroke-width="2.2"/>'
            f"</g>"
            + _render_brand_icon(icon, cx, cy, t)
        )

    cx_plus = start_x + len(keys) * step
    discs.append(
        f'<g filter="url(#discShadow)">'
        f'<circle cx="{cx_plus:.1f}" cy="{cy:.0f}" r="{r:.0f}" fill="{t.disc_bg}" stroke="{t.ring}" stroke-width="2.2"/>'
        f"</g>"
        f'<text x="{cx_plus:.1f}" y="{cy + 4.5:.1f}" text-anchor="middle" font-family="{f_mono}" '
        f'font-size="13" font-weight="600" fill="{t.label_fg}">+4</text>'
    )

    if lang == "en":
        eyebrow = "WORKS WITH"
        ls = "3.4"
        aria = "Supported AI coding tools"
    else:
        eyebrow = "支持以下 AI 工具"
        ls = "1.8"
        aria = "支持的 AI 编程工具"

    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w} {h}" width="{w}" height="{h}" '
        f'role="img" aria-label="{_esc(aria)}">\n'
        f"  <defs>\n"
        f'    <filter id="discShadow" x="-28%" y="-28%" width="156%" height="175%">\n'
        f'      <feDropShadow dx="0" dy="2" stdDeviation="3" flood-color="#000000" flood-opacity="{t.shadow_op}"/>\n'
        f"    </filter>\n"
        f"  </defs>\n"
        f'  <text x="{w / 2:.1f}" y="22" text-anchor="middle" font-family="{f_mono}" '
        f'font-size="11.5" font-weight="600" letter-spacing="{ls}" fill="{t.label_fg}">{_esc(eyebrow)}</text>\n'
        f'  {"".join(discs)}\n'
        f"</svg>\n"
    )


def main() -> int:
    # Remove any legacy SVGs that should no longer be shipped.
    for pattern in ("agent-dock-*.svg", "bento-*.svg"):
        for stale in UI_DIR.glob(pattern):
            stale.unlink()

    for lang in ("en", "zh"):
        for mode in ("dark", "light"):
            _validate_and_write(UI_DIR / f"hero-{lang}-{mode}.svg", build_hero_svg(lang, mode))
            _validate_and_write(UI_DIR / f"works-with-{lang}-{mode}.svg", build_works_with_svg(lang, mode))

    print("GENERATED:", sorted(p.name for p in UI_DIR.glob("*.svg")))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
