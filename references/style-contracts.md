# Style contracts and presets

`StyleContract` in `memo_docx/models.py` is the single source of truth shared by preset builders, compilation post-processing, lossless remediation, template extraction, and Schematron QA.

## Built-in presets

| Preset | Contract JSON | Reference `.docx` | Body size | Margins (T/B/L/R cm) | Content width | Intended use |
| --- | --- | --- | --- | --- | --- | --- |
| `monograph` | `memo_docx/assets/presets/monograph.json` | `memo_docx/assets/presets/monograph.docx` | 10.5 pt | 2.2 / 2.2 / 2.4 / 2.4 | 16.2 cm | Full research specifications and technical memos |
| `brief` | `memo_docx/assets/presets/brief.json` | `memo_docx/assets/presets/brief.docx` | 8.8 pt | 1.25 / 1.25 / 2.4 / 2.4 | 16.2 cm | Dense 3 to 5 page offline briefings |

Regenerate both `.docx` reference templates after editing JSON contracts:

```bash
memo-docx build-presets
```

## Corporate and non-monochrome contracts

Built-in presets enforce pure monochrome (`monochrome: true`, `text_color_hex: "000000"`). To preserve a team or corporate palette:

1. Extract a contract and sanitized reference `.docx` from an exemplar file:
   ```bash
   memo-docx extract-template corporate_exemplar.docx -o tpl --name brand
   ```
   When the exemplar uses colored heading styles or shaded table headers, `extract-template` emits `monochrome: false` and records `h1.color_hex`, `h2.color_hex`, `h3.color_hex`, and `booktabs.forbid_shading: false`.
2. When remediating an existing `.docx` in place without stripping its colors or fills, pass `--no-monochrome` (and optionally `--no-tables`, `--no-headings`, or `--no-latex` for selective cleanup).

## Default font stack and CI substitutes

Templates declare Office desktop fonts by default so Microsoft Word opens with native metrics. Linux Docker CI maps the same font names via `docker/fonts-local.conf`.

| Role | Office default | Linux Docker CI alias |
| --- | --- | --- |
| Latin body and headings | `Times New Roman` | `Liberation Serif` |
| East Asian CJK | `宋体` | `Noto Serif CJK SC` |
| OMML math | `Cambria Math` | `STIX Two Math` |

## Named style hierarchy

`ensure_style_definitions` in `memo_docx/ooxml.py` defines these styles in `word/styles.xml`:

- Headings with `w:outlineLvl` and `w:keepNext`: `Heading1` (`outlineLvl=0`, 0.75 pt bottom rule), `Heading2` (`outlineLvl=1`), `Heading3` (`outlineLvl=2`).
- Body styles inheriting from `Normal`: `BodyText`, `FirstParagraph`, `Compact`.
- Front matter without `w:outlineLvl`: `Title` (centered, borderless, omitted from Navigation Pane and TOC), `Subtitle`, `MemoMeta`, `Abstract` (top 1.0 pt rule, bottom 0.5 pt rule).
- Captions and notes: `Caption`, `TableCaption`, `ImageCaption`, `CaptionedFigure`, `TableNote`, `Bibliography`.
- Code and TOC: `SourceCode`, `VerbatimChar`, `TOCHeading`, `TOC1`, `TOC2`, `TOC3`.

## CSV data-binding schemas and formatters

`csv-table` blocks accept either flat lists or per-column mappings, and accept either `label:` or `id:` for `@tbl:<id>` cross-references:

```yaml
source: data/results.csv
id: tbl:results
caption: "Out-of-sample portfolio performance."
note: "All metrics computed strictly out of sample."
where:
  split: test
columns:
  - col: model
    header: Model
  - col: sharpe
    header: Sharpe
    format: num2
  - col: max_dd
    header: Max Drawdown
    format: pct1
```

Flat shorthand works identically:

```yaml
source: data/results.csv
label: results
caption: "Out-of-sample portfolio performance."
columns: [model, sharpe, max_dd]
headers: [Model, Sharpe, Max Drawdown]
formats:
  sharpe: num2
  max_dd: pct1
```

Supported formatters in `memo_docx/databind.py`:

- `raw`: trimmed literal string
- `int`: rounded integer
- `num1`, `num2`, `num3`: fixed decimals
- `signed_num2`: explicit `+` or `-` sign with 2 decimals
- `pct0`, `pct1`, `pct2`, `signed_pct2`: multiplies decimal ratios by 100 and appends `%`
- `pct_raw2`: formats values already scaled in percentage units with 2 decimals and `%`

## Built-in CSL aliases

| Alias | Bundled file | Citation format |
| --- | --- | --- |
| `en-numeric` | `memo_docx/assets/csl/memo-numeric-en.csl` | Numeric `[1]` |
| `en-author-date` | `memo_docx/assets/csl/memo-author-date-en.csl` | Author-year `(Smith, 2024)` |
| `zh-gbt7714` | `memo_docx/assets/csl/memo-gbt7714-numeric.csl` | Chinese GB/T 7714 numeric `[1]` |
