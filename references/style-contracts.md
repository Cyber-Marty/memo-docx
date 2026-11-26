# Style contracts and presets

`StyleContract` in [models.py](../memo_docx/models.py) is the single source of truth shared by preset builders, compilation post-processing, lossless remediation, template extraction, and Schematron QA.

## Built-in presets

| Preset | Contract JSON | Reference `.docx` | Body size | Margins (T/B/L/R cm) | Content width | Intended use |
| --- | --- | --- | --- | --- | --- | --- |
| `monograph` | [monograph.json](../assets/presets/monograph.json) | [monograph.docx](../assets/presets/monograph.docx) | 10.5 pt | 2.2 / 2.2 / 2.4 / 2.4 | 16.2 cm | Full research specifications and technical memos |
| `brief` | [brief.json](../assets/presets/brief.json) | [brief.docx](../assets/presets/brief.docx) | 8.8 pt | 1.25 / 1.25 / 2.4 / 2.4 | 16.2 cm | Dense 3 to 5 page offline briefings |

Regenerate both `.docx` reference templates after editing JSON contracts.

```bash
python scripts/memo_docx_cli.py build-presets
```

## Default font stack and CI substitutes

Templates declare Office desktop fonts by default so Microsoft Word opens with native metrics. Linux Docker CI maps the same font names via [docker/fonts-local.conf](../docker/fonts-local.conf).

| Role | Office default | Linux Docker CI alias |
| --- | --- | --- |
| Latin body and headings | `Times New Roman` | `Liberation Serif` |
| East Asian CJK | `宋体` | `Noto Serif CJK SC` |
| OMML math | `Cambria Math` | `STIX Two Math` |

## Named style hierarchy

`ensure_style_definitions` in [ooxml.py](../memo_docx/ooxml.py) defines these styles in `word/styles.xml`:

- Headings with `w:outlineLvl` and `w:keepNext`: `Heading1` (`outlineLvl=0`, 0.75 pt bottom rule), `Heading2` (`outlineLvl=1`), `Heading3` (`outlineLvl=2`).
- Body styles inheriting from `Normal`: `BodyText`, `FirstParagraph`, `Compact`.
- Front matter: `Title`, `Subtitle`, `MemoMeta`, `Abstract` (top 1.0 pt rule, bottom 0.5 pt rule).
- Captions and notes: `Caption`, `TableCaption`, `ImageCaption`, `TableNote`, `Bibliography`.
- Code and TOC: `SourceCode`, `VerbatimChar`, `TOC1`, `TOC2`, `TOC3`.

## CSV data-binding formatters

`FORMATTERS` in [databind.py](../memo_docx/databind.py) supports these column and inline value formatters:

- `raw`: trimmed literal string.
- `int`: rounded integer.
- `num1`, `num2`, `num3`: fixed decimals.
- `signed_num2`: explicit `+`/`-` sign with 2 decimals.
- `pct0`, `pct1`, `pct2`, `signed_pct2`: multiplies decimal ratios by 100 and appends `%`.
- `pct_raw2`: formats values already scaled in percentage units with 2 decimals and `%`.

## Built-in CSL aliases

| Alias | File | Citation format |
| --- | --- | --- |
| `en-numeric` | [memo-numeric-en.csl](../assets/csl/memo-numeric-en.csl) | Numeric `[1]` |
| `en-author-date` | [memo-author-date-en.csl](../assets/csl/memo-author-date-en.csl) | Author-year `(Smith, 2024)` |
| `zh-gbt7714` | [memo-gbt7714-numeric.csl](../assets/csl/memo-gbt7714-numeric.csl) | Chinese GB/T 7714 numeric `[1]` |
