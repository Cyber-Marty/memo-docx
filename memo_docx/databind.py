"""CSV data-binding directives and SHA-256 artifact hash verification."""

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

_CSV_TABLE_FENCE_RE = re.compile(
    r"(?m)^[ \t]*```csv-table[ \t]*\r?\n(.*?)\r?\n[ \t]*```[ \t]*$",
    re.DOTALL,
)

_CODE_FENCE_SPLIT_RE = re.compile(
    r"(?m)(^[ \t]*```[^\n]*\r?\n.*?\r?\n[ \t]*```[ \t]*$)",
    re.DOTALL,
)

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
    """Format a raw CSV cell string using a named formatter from FORMATTERS."""
    formatter = FORMATTERS.get(fmt)
    if formatter is None:
        supported = ", ".join(sorted(FORMATTERS))
        raise ValueError(f"Unsupported formatter {fmt!r}. Expected one of: {supported}")
    return formatter(value)


def verify_hash_manifest(manifest_path: Path, base_dir: Path) -> dict[str, str]:
    """Verify SHA-256 digests listed in a JSON or YAML manifest relative to base_dir."""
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
        try:
            int(expected_hex, 16)
        except ValueError as exc:
            raise ValueError(f"Expected SHA-256 for {rel_path!r} is not valid hex: {expected!r}") from exc

        target = base_dir / rel_path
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
        columns = tuple(str(c) for c in columns_raw) if columns_raw is not None else None

        headers_raw = data.get("headers")
        headers: tuple[str, ...] | dict[str, str] | None = None
        if isinstance(headers_raw, dict):
            headers = {str(k): str(v) for k, v in headers_raw.items()}
        elif isinstance(headers_raw, list):
            headers = tuple(str(h) for h in headers_raw)
        elif headers_raw is not None:
            raise ValueError("csv-table 'headers' must be a list or mapping.")

        formats_raw = data.get("formats")
        formats: tuple[str, ...] | dict[str, str] | None = None
        if isinstance(formats_raw, dict):
            formats = {str(k): str(v) for k, v in formats_raw.items()}
        elif isinstance(formats_raw, list):
            formats = tuple(str(f) for f in formats_raw)
        elif formats_raw is not None:
            raise ValueError("csv-table 'formats' must be a list or mapping.")

        where_raw = data.get("where")
        if where_raw is not None and not isinstance(where_raw, dict):
            raise ValueError("csv-table 'where' must be a column->value mapping.")

        return cls(
            source=str(data["source"]),
            caption=str(data["caption"]) if data.get("caption") is not None else None,
            label=str(data["label"]) if data.get("label") is not None else None,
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


def _escape_md_cell(text: str) -> str:
    return " ".join(text.replace("|", "\\|").splitlines()).strip()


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
) -> str:
    csv_path = base_dir / directive.source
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
        "| " + " | ".join(_escape_md_cell(h) for h in headers) + " |",
        "| " + " | ".join("---" for _ in headers) + " |",
    ]
    for row in rows:
        formatted = [
            _escape_md_cell(format_cell(row.get(col, ""), fmt))
            for col, fmt in zip(columns, col_formats)
        ]
        lines.append("| " + " | ".join(formatted) + " |")

    blocks: list[str] = ["\n".join(lines)]

    if directive.caption or directive.label:
        caption_parts: list[str] = []
        if directive.caption:
            caption_parts.append(directive.caption.strip())
        if directive.label:
            clean_label = directive.label.strip()
            if clean_label.startswith("tbl:"):
                clean_label = clean_label[4:]
            caption_parts.append(f"{{#tbl:{clean_label}}}")
        blocks.append(": " + " ".join(caption_parts))

    if directive.note:
        note_body = directive.note.strip()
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
        key_col, key_val = sel.split("=", 1)
        key_col = key_col.strip()
        key_val = key_val.strip()
        if key_col not in fieldnames:
            raise ValueError(f"Selector column {key_col!r} not found in {source}. Available: {fieldnames}")
        for row in rows:
            if row.get(key_col, "").strip() == key_val:
                return row
        raise ValueError(f"No row matching {key_col}={key_val!r} in {source}")

    try:
        idx = int(sel)
    except ValueError as exc:
        raise ValueError(f"Invalid row selector {selector!r} for {source}; use 0-based index or col=val.") from exc
    if idx < 0 or idx >= len(rows):
        raise ValueError(f"Row index {idx} out of range for {source} ({len(rows)} rows).")
    return rows[idx]


def _expand_inline_directives(
    text: str,
    base_dir: Path,
    cache: dict[Path, tuple[list[str], list[dict[str, str]]]],
) -> str:
    def _replace(match: re.Match[str]) -> str:
        rel_path, selector, column, fmt = match.groups()
        fmt_name = (fmt or "raw").strip()
        col_name = column.strip()
        fieldnames, rows = _load_csv_rows(base_dir / rel_path.strip(), cache)
        if col_name not in fieldnames:
            raise ValueError(f"Column {col_name!r} not found in {rel_path}. Available: {fieldnames}")
        row = _select_row(rows, fieldnames, selector, rel_path)
        return format_cell(row.get(col_name, ""), fmt_name)

    parts = _CODE_FENCE_SPLIT_RE.split(text)
    for idx in range(0, len(parts), 2):
        parts[idx] = _INLINE_CSV_RE.sub(_replace, parts[idx])
    return "".join(parts)


def resolve_data_directives(md_text: str, base_dir: Path) -> str:
    """Expand fenced csv-table blocks and inline {{csv:...}} bindings against CSV files in base_dir."""
    cache: dict[Path, tuple[list[str], list[dict[str, str]]]] = {}

    def _replace_table(match: re.Match[str]) -> str:
        directive = _CsvTableDirective.from_yaml(match.group(1))
        return _render_csv_table(directive, base_dir, cache)

    expanded = _CSV_TABLE_FENCE_RE.sub(_replace_table, md_text)
    return _expand_inline_directives(expanded, base_dir, cache)
