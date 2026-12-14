from __future__ import annotations

import csv
import hashlib
import math
import re
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import yaml

_MISSING_TOKENS = frozenset({"", "na", "n/a", "nan", "none", "null", "—", "-"})

_FENCE_OPEN_RE = re.compile(r"^ {0,3}(`{3,}|~{3,})(.*)$")
_FENCE_CLOSE_RE = re.compile(r"^ {0,3}(`{3,}|~{3,})[ \t]*$")
_HEX_DIGEST_RE = re.compile(r"^[0-9a-f]+$")
_MD_LITERAL_RE = re.compile(r"([\\$*_`\[\]<>])")

_INLINE_CSV_RE = re.compile(
    r"\{\{csv:([^:{}]+):([^:{}]+):([^:{}]+)(?::([^:{}]+))?\}\}"
)


def _parse_float(value: str) -> float | None:
    stripped = value.strip()
    if stripped.lower() in _MISSING_TOKENS:
        return None
    cleaned = stripped.replace(",", "")
    try:
        parsed = float(cleaned)
    except ValueError as exc:
        raise ValueError(f"Expected numeric value, got {value!r}") from exc
    if math.isnan(parsed) or math.isinf(parsed):
        return None
    return parsed


def _fmt_raw(value: str) -> str:
    return value.strip()


def _fmt_int(value: str) -> str:
    num = _parse_float(value)
    return "—" if num is None else f"{int(round(num))}"


def _fmt_fixed(digits: int, *, signed: bool = False, scale: float = 1.0, suffix: str = "") -> Callable[[str], str]:
    sign = "+" if signed else ""

    def _formatter(value: str) -> str:
        num = _parse_float(value)
        if num is None:
            return "—"
        return f"{num * scale:{sign}.{digits}f}{suffix}"

    return _formatter


FORMATTERS: dict[str, Callable[[str], str]] = {
    "raw": _fmt_raw,
    "int": _fmt_int,
    "num1": _fmt_fixed(1),
    "num2": _fmt_fixed(2),
    "num3": _fmt_fixed(3),
    "signed_num2": _fmt_fixed(2, signed=True),
    "pct0": _fmt_fixed(0, scale=100.0, suffix="%"),
    "pct1": _fmt_fixed(1, scale=100.0, suffix="%"),
    "pct2": _fmt_fixed(2, scale=100.0, suffix="%"),
    "signed_pct2": _fmt_fixed(2, signed=True, scale=100.0, suffix="%"),
    "pct_raw2": _fmt_fixed(2, suffix="%"),
}


def format_cell(value: str, fmt: str = "raw") -> str:
    formatter = FORMATTERS.get(fmt)
    if formatter is None:
        supported = ", ".join(sorted(FORMATTERS))
        raise ValueError(f"Unsupported formatter {fmt!r}. Expected one of: {supported}")
    return formatter(value)


def _resolve_contained_path(base_dir: Path, rel_path: str) -> Path:
    cleaned = rel_path.strip()
    if not cleaned:
        raise ValueError("Path cannot be empty.")
    base_root = base_dir.resolve()
    resolved = (base_root / cleaned).resolve()
    if not resolved.is_relative_to(base_root):
        raise ValueError(f"Path escapes base directory {base_dir}: {rel_path!r}")
    return resolved


def verify_hash_manifest(manifest_path: Path, base_dir: Path) -> dict[str, str]:
    if not manifest_path.is_file():
        raise FileNotFoundError(f"Hash manifest not found: {manifest_path}")

    raw_text = manifest_path.read_text(encoding="utf-8")
    payload = yaml.safe_load(raw_text)
    if not isinstance(payload, dict):
        raise ValueError(f"Hash manifest {manifest_path} must map relative paths to SHA-256 digests.")

    verified: dict[str, str] = {}
    for rel_path, expected in payload.items():
        if not isinstance(rel_path, str) or not rel_path.strip():
            raise ValueError(f"Invalid manifest path key: {rel_path!r}")
        if not isinstance(expected, str) or not expected.strip():
            raise ValueError(f"Invalid expected SHA-256 digest for {rel_path!r}: {expected!r}")

        expected_hex = expected.strip().lower()
        if not _HEX_DIGEST_RE.fullmatch(expected_hex):
            raise ValueError(f"Expected SHA-256 for {rel_path!r} is not valid hex: {expected!r}")
        if not (8 <= len(expected_hex) <= 64):
            raise ValueError(
                f"Expected SHA-256 prefix for {rel_path!r} must be 8 to 64 hex chars, got {len(expected_hex)}: {expected!r}"
            )

        target = _resolve_contained_path(base_dir, rel_path)
        if not target.is_file():
            raise FileNotFoundError(f"Manifest artifact not found: {rel_path} (resolved: {target})")

        actual_hex = hashlib.sha256(target.read_bytes()).hexdigest()
        if not actual_hex.startswith(expected_hex):
            raise ValueError(
                f"SHA-256 mismatch for {rel_path}: expected prefix {expected_hex}, got {actual_hex}"
            )
        verified[rel_path] = actual_hex
    return verified


@dataclass(frozen=True)
class _CsvTableDirective:
    source: str
    caption: str | None = None
    label: str | None = None
    note: str | None = None
    columns: tuple[str, ...] | None = None
    headers: tuple[str, ...] | dict[str, str] | None = None
    formats: tuple[str, ...] | dict[str, str] | None = None
    where: dict[str, Any] | None = None

    @classmethod
    def from_yaml(cls, raw_yaml: str) -> _CsvTableDirective:
        data = yaml.safe_load(raw_yaml)
        if not isinstance(data, dict) or not data.get("source"):
            raise ValueError("csv-table block must be a YAML mapping with a 'source' field.")

        columns_raw = data.get("columns")
        headers_raw = data.get("headers")
        formats_raw = data.get("formats")

        inline_headers: dict[str, str] = {}
        inline_formats: dict[str, str] = {}
        columns: tuple[str, ...] | None = None
        if columns_raw is not None:
            if not isinstance(columns_raw, list):
                raise ValueError("csv-table 'columns' must be a list of column names or column mappings.")
            parsed_cols: list[str] = []
            for item in columns_raw:
                if isinstance(item, dict):
                    col_key = item.get("col") or item.get("name") or item.get("field") or item.get("key")
                    if not col_key:
                        raise ValueError("csv-table column mapping requires 'col' (or 'name'/'field').")
                    col_str = str(col_key)
                    parsed_cols.append(col_str)
                    hdr_val = item.get("header") if item.get("header") is not None else item.get("title")
                    if hdr_val is not None:
                        inline_headers[col_str] = str(hdr_val)
                    fmt_val = item.get("format") if item.get("format") is not None else item.get("fmt")
                    if fmt_val is not None:
                        inline_formats[col_str] = str(fmt_val)
                else:
                    parsed_cols.append(str(item))
            columns = tuple(parsed_cols)

        headers: tuple[str, ...] | dict[str, str] | None = None
        if isinstance(headers_raw, dict):
            headers = {**inline_headers, **{str(k): str(v) for k, v in headers_raw.items()}}
        elif isinstance(headers_raw, list):
            headers = tuple(str(h) for h in headers_raw)
        elif headers_raw is not None:
            raise ValueError("csv-table 'headers' must be a list or mapping.")
        elif inline_headers:
            headers = inline_headers

        formats: tuple[str, ...] | dict[str, str] | None = None
        if isinstance(formats_raw, dict):
            formats = {**inline_formats, **{str(k): str(v) for k, v in formats_raw.items()}}
        elif isinstance(formats_raw, list):
            formats = tuple(str(f) for f in formats_raw)
        elif formats_raw is not None:
            raise ValueError("csv-table 'formats' must be a list or mapping.")
        elif inline_formats:
            formats = inline_formats

        where_raw = data.get("where")
        if where_raw is not None and not isinstance(where_raw, dict):
            raise ValueError("csv-table 'where' must be a column->value mapping.")

        raw_label = data.get("label") if data.get("label") is not None else data.get("id")

        return cls(
            source=str(data["source"]),
            caption=str(data["caption"]) if data.get("caption") is not None else None,
            label=str(raw_label) if raw_label is not None else None,
            note=str(data["note"]) if data.get("note") is not None else None,
            columns=columns,
            headers=headers,
            formats=formats,
            where={str(k): v for k, v in where_raw.items()} if where_raw is not None else None,
        )


def _load_csv_rows(csv_path: Path, cache: dict[Path, tuple[list[str], list[dict[str, str]]]]) -> tuple[list[str], list[dict[str, str]]]:
    resolved = csv_path.resolve()
    cached = cache.get(resolved)
    if cached is not None:
        return cached
    if not csv_path.is_file():
        raise FileNotFoundError(f"CSV data source not found: {csv_path}")
    with csv_path.open("r", encoding="utf-8-sig", newline="") as fh:
        reader = csv.DictReader(fh)
        if reader.fieldnames is None:
            raise ValueError(f"CSV file has no header row: {csv_path}")
        fieldnames = [name.strip() for name in reader.fieldnames]
        rows: list[dict[str, str]] = []
        for raw_row in reader:
            row = {k.strip(): (v if v is not None else "") for k, v in raw_row.items() if k is not None}
            rows.append(row)
    result = (fieldnames, rows)
    cache[resolved] = result
    return result


def _escape_md_literal(text: str) -> str:
    return _MD_LITERAL_RE.sub(r"\\\1", text)


def _escape_md_cell(text: str) -> str:
    return " ".join(text.replace("|", "\\|").splitlines()).strip()


def _escape_md_header(text: str) -> str:
    cell = _escape_md_cell(text)
    unescaped_dollars = len(re.findall(r"(?<!\\)\$", cell))
    if unescaped_dollars % 2 == 1:
        cell = re.sub(r"(?<!\\)\$", r"\\$", cell)
    return cell


def _resolve_csv_source(
    base_dir: Path,
    rel_path: str,
    allowed_resolved: set[Path] | None,
) -> Path:
    csv_path = _resolve_contained_path(base_dir, rel_path)
    if allowed_resolved is not None and csv_path not in allowed_resolved:
        raise ValueError(
            f"CSV data source {rel_path!r} is not covered by the verified hash manifest."
        )
    return csv_path


def _matches_where(row: dict[str, str], where: dict[str, Any]) -> bool:
    for col, expected in where.items():
        actual = row[col].strip()
        if isinstance(expected, list):
            allowed = {str(v).strip() for v in expected}
            if actual not in allowed:
                return False
        elif actual != str(expected).strip():
            return False
    return True


def _render_csv_table(
    directive: _CsvTableDirective,
    base_dir: Path,
    cache: dict[Path, tuple[list[str], list[dict[str, str]]]],
    *,
    allowed_resolved: set[Path] | None = None,
) -> str:
    csv_path = _resolve_csv_source(base_dir, directive.source, allowed_resolved)
    fieldnames, rows = _load_csv_rows(csv_path, cache)
    field_set = set(fieldnames)

    columns = list(directive.columns) if directive.columns is not None else list(fieldnames)
    for col in columns:
        if col not in field_set:
            raise ValueError(f"Column {col!r} not found in {directive.source}. Available: {fieldnames}")

    if directive.where:
        for col in directive.where:
            if col not in field_set:
                raise ValueError(f"Filter column {col!r} not found in {directive.source}. Available: {fieldnames}")
        rows = [row for row in rows if _matches_where(row, directive.where)]

    if directive.headers is None:
        headers = list(columns)
    elif isinstance(directive.headers, dict):
        headers = [directive.headers.get(col, col) for col in columns]
    else:
        if len(directive.headers) != len(columns):
            raise ValueError(
                f"csv-table 'headers' length ({len(directive.headers)}) must match 'columns' length ({len(columns)})."
            )
        headers = list(directive.headers)

    if directive.formats is None:
        col_formats = ["raw"] * len(columns)
    elif isinstance(directive.formats, dict):
        col_formats = [directive.formats.get(col, "raw") for col in columns]
    else:
        if len(directive.formats) != len(columns):
            raise ValueError(
                f"csv-table 'formats' length ({len(directive.formats)}) must match 'columns' length ({len(columns)})."
            )
        col_formats = list(directive.formats)

    lines: list[str] = [
        "| " + " | ".join(_escape_md_header(h) for h in headers) + " |",
        "| " + " | ".join("---" for _ in headers) + " |",
    ]
    for row in rows:
        formatted = [
            _escape_md_cell(_escape_md_literal(format_cell(row.get(col, ""), fmt)))
            for col, fmt in zip(columns, col_formats)
        ]
        lines.append("| " + " | ".join(formatted) + " |")

    blocks: list[str] = ["\n".join(lines)]

    if directive.caption or directive.label:
        caption_parts: list[str] = []
        if directive.caption:
            caption_parts.append(
                _expand_inline_directives(
                    directive.caption.strip(),
                    base_dir,
                    cache,
                    allowed_resolved=allowed_resolved,
                )
            )
        if directive.label:
            clean_label = directive.label.strip()
            if clean_label.startswith("tbl:"):
                clean_label = clean_label[4:]
            caption_parts.append(f"{{#tbl:{clean_label}}}")
        blocks.append(": " + " ".join(caption_parts))

    if directive.note:
        note_body = _expand_inline_directives(
            directive.note.strip(),
            base_dir,
            cache,
            allowed_resolved=allowed_resolved,
        )
        if not re.match(r"^(?:\*\*)?(?:Note|注)(?:\*\*)?\s*[:：]", note_body, flags=re.IGNORECASE):
            if re.search(r"[\u4e00-\u9fff]", note_body):
                note_body = f"**注**：{note_body}"
            else:
                note_body = f"**Note**: {note_body}"
        blocks.append(f'::: {{custom-style="TableNote"}}\n{note_body}\n:::')

    return "\n\n".join(blocks)


def _select_row(rows: list[dict[str, str]], fieldnames: list[str], selector: str, source: str) -> dict[str, str]:
    sel = selector.strip()
    if "=" in sel:
        parts = [part.strip() for part in re.split(r"[,&]", sel)]
        if any(not part or "=" not in part for part in parts):
            raise ValueError(
                f"Invalid row selector {selector!r} for {source}; use 0-based index or col=val[,col2=val2]."
            )
        conditions: list[tuple[str, str]] = []
        for part in parts:
            key_col, key_val = part.split("=", 1)
            key_col = key_col.strip()
            key_val = key_val.strip()
            if key_col not in fieldnames:
                raise ValueError(f"Selector column {key_col!r} not found in {source}. Available: {fieldnames}")
            conditions.append((key_col, key_val))

        matches = [
            row
            for row in rows
            if all(row.get(col, "").strip() == val for col, val in conditions)
        ]
        if not matches:
            raise ValueError(f"No row matching {sel!r} in {source}")
        if len(matches) > 1:
            raise ValueError(
                f"Ambiguous row selector {selector!r} matched {len(matches)} rows in {source}"
            )
        return matches[0]

    try:
        idx = int(sel)
    except ValueError as exc:
        raise ValueError(f"Invalid row selector {selector!r} for {source}; use 0-based index or col=val.") from exc
    if idx < 0 or idx >= len(rows):
        raise ValueError(f"Row index {idx} out of range for {source} ({len(rows)} rows).")
    return rows[idx]


def _find_backtick_close_before_blank_line(text: str, start: int, run_len: int) -> int | None:
    n = len(text)
    pos = start
    while pos < n:
        ch = text[pos]
        if ch == "\n":
            blank_pos = pos + 1
            while blank_pos < n and text[blank_pos] in (" ", "\t"):
                blank_pos += 1
            if blank_pos < n and text[blank_pos] in ("\r", "\n"):
                return None
            pos += 1
        elif ch == "`":
            end = pos
            while end < n and text[end] == "`":
                end += 1
            if end - pos == run_len:
                return end
            pos = end
        else:
            pos += 1
    return None


def _expand_inline_directives(
    text: str,
    base_dir: Path,
    cache: dict[Path, tuple[list[str], list[dict[str, str]]]],
    *,
    allowed_resolved: set[Path] | None = None,
) -> str:
    def _replace(match: re.Match[str]) -> str:
        rel_path, selector, column, fmt = match.groups()
        fmt_name = (fmt or "raw").strip()
        col_name = column.strip()
        csv_path = _resolve_csv_source(base_dir, rel_path, allowed_resolved)
        fieldnames, rows = _load_csv_rows(csv_path, cache)
        if col_name not in fieldnames:
            raise ValueError(f"Column {col_name!r} not found in {rel_path}. Available: {fieldnames}")
        row = _select_row(rows, fieldnames, selector, rel_path)
        return _escape_md_literal(format_cell(row.get(col_name, ""), fmt_name))

    n = len(text)
    out: list[str] = []
    idx = 0
    while idx < n:
        ch = text[idx]
        if ch == "\\" and idx + 1 < n and text[idx + 1] in ("\\", "`"):
            out.append(text[idx : idx + 2])
            idx += 2
            continue
        if ch == "`":
            run_end = idx
            while run_end < n and text[run_end] == "`":
                run_end += 1
            close_end = _find_backtick_close_before_blank_line(text, run_end, run_end - idx)
            if close_end is not None:
                out.append(text[idx:close_end])
                idx = close_end
            else:
                out.append(text[idx:run_end])
                idx = run_end
            continue
        if text.startswith("{{csv:", idx):
            match = _INLINE_CSV_RE.match(text, idx)
            if match is not None:
                out.append(_replace(match))
                idx = match.end()
                continue
        next_candidates = [pos for marker in ("\\", "`", "{{csv:") if (pos := text.find(marker, idx + 1)) != -1]
        next_idx = min(next_candidates) if next_candidates else n
        out.append(text[idx:next_idx])
        idx = next_idx
    return "".join(out)


def resolve_data_directives(
    md_text: str,
    base_dir: Path,
    *,
    allowed_files: set[Path] | None = None,
) -> str:
    cache: dict[Path, tuple[list[str], list[dict[str, str]]]] = {}
    allowed_resolved = {p.resolve() for p in allowed_files} if allowed_files is not None else None

    out_chunks: list[str] = []
    plain_buf: list[str] = []
    fence_char: str | None = None
    fence_len = 0
    fence_lines: list[str] = []
    fence_is_csv_table = False

    def _flush_plain() -> None:
        if not plain_buf:
            return
        out_chunks.append(
            _expand_inline_directives(
                "".join(plain_buf),
                base_dir,
                cache,
                allowed_resolved=allowed_resolved,
            )
        )
        plain_buf.clear()

    for line in md_text.splitlines(keepends=True):
        stripped = line.rstrip("\r\n")
        if fence_char is None:
            m_open = _FENCE_OPEN_RE.match(stripped)
            if m_open:
                fence_seq, info = m_open.group(1), m_open.group(2)
                fchar = fence_seq[0]
                if not (fchar == "`" and "`" in info):
                    _flush_plain()
                    fence_char = fchar
                    fence_len = len(fence_seq)
                    fence_lines = [line]
                    fence_is_csv_table = info.strip() == "csv-table"
                    continue
            plain_buf.append(line)
            continue

        m_close = _FENCE_CLOSE_RE.match(stripped)
        if m_close and m_close.group(1)[0] == fence_char and len(m_close.group(1)) >= fence_len:
            if fence_is_csv_table:
                directive = _CsvTableDirective.from_yaml("".join(fence_lines[1:]))
                rendered = _render_csv_table(
                    directive,
                    base_dir,
                    cache,
                    allowed_resolved=allowed_resolved,
                )
                out_chunks.append(rendered + line[len(stripped) :])
            else:
                fence_lines.append(line)
                out_chunks.extend(fence_lines)
            fence_char = None
            fence_len = 0
            fence_lines = []
            fence_is_csv_table = False
            continue

        fence_lines.append(line)

    _flush_plain()
    if fence_char is not None:
        out_chunks.extend(fence_lines)
    return "".join(out_chunks)
