---
name: memo-docx
description: >-
  Compile Markdown, LaTeX, CSV tables, and BibTeX into academic-grade Word (.docx)
  research memos, or losslessly remediate existing .docx drafts with optional Word
  Tracked Changes (--redline), Schematron OOXML validation, and rendered-page visual QA.
  Use when creating or fixing offline technical specifications, research briefings,
  quantitative model memos, or structured Word reports that need real heading styles,
  Booktabs tables, editable OMML equations, and live SEQ/REF/TOC fields.
---

# memo-docx

Deterministic Word (`.docx`) engineering for research memos, technical specifications, and offline briefings. This skill is built for internal briefings and study documentation. Do not represent its presets as publisher-approved journal submission templates.

## First check

Verify the local toolchain before running any document build.

```bash
python scripts/memo_docx_cli.py doctor --json
```

Confirm `ready_for_compile` is `true`. Check `ready_for_visual_ci` before running visual renders.

## Choose the mode

Pick one mode from the user's input artifact.

| Input artifact | Command | Output |
| --- | --- | --- |
| Markdown, LaTeX, CSV, and optional BibTeX | `compile` | New `.docx` with real styles, OMML math, Booktabs tables, and `SEQ`/`REF`/`TOC` fields |
| Existing messy `.docx` draft | `remediate` | Losslessly patched `.docx` that keeps `comments.xml`, media, and prior tracked changes |
| Existing `.docx` needing reviewer redlines | `remediate --redline` | Same remediation with changes wrapped in `w:ins`, `w:del`, `w:pPrChange`, and `w:rPrChange` |
| Team or school exemplar `.docx` | `extract-template` | Custom `StyleContract` JSON plus empty-body `reference.docx` |

## Mode 1: Compile from Markdown and CSV

Use `monograph` for full specifications (10.5 pt body, spacious margins) or `brief` for dense 3 to 5 page handouts (8.8 pt body, 1.25 cm top and bottom margins).

```bash
python scripts/memo_docx_cli.py compile memo.md -o out.docx \
  --preset monograph \
  --bibliography references.bib \
  --csl en-numeric \
  --header-title "Research Memo Title" \
  --toc \
  --verify-hashes hashes.json \
  --json
```

Use `--csl zh-gbt7714` for Chinese GB/T 7714 numeric references or `--csl en-author-date` for English author-date citations.

### Authoring rules for Markdown inputs

- Quote YAML strings inside `csv-table` fences when they contain a colon (`caption: "Table 1: Summary"`).
- Put `{#eq:id}` after display math blocks (`$$ ... $$ {#eq:id}`) to create 2-column borderless equation tables with `SEQ Equation` fields and bookmarks.
- Reference equations, tables, and figures with `@eq:id`, `@tbl:id`, and `@fig:id`. The Lua filter intercepts them before `citeproc` and converts them into native Word `REF` fields.
- Bind inline metrics from verified CSV files with `{{csv:data/summary.csv:key_col=key_val:target_col:pct1}}`. Never copy numbers from CSV outputs by hand.
- Wrap abstracts in `::: {.abstract} ... :::`, metadata lines in `::: {.memo-meta} ... :::`, and standalone notes in `::: {.table-note} ... :::`.

## Mode 2: Lossless remediation of an existing `.docx`

Never rebuild a collaborator's `.docx` from scratch with `Document()`. Run `remediate` so OPC parts (`word/comments.xml`, `word/media/*`, footnotes, and prior tracked changes) stay intact.

```bash
python scripts/memo_docx_cli.py remediate draft.docx -o clean.docx \
  --preset monograph \
  --json
```

Add `--redline --author "ReviewerName"` when the recipient expects Word Review redlines. Running `remediate` twice without `--redline` is idempotent.

## Extract a custom template

When a user supplies their own styled `.docx`, extract its contract and reference doc before compiling or remediating.

```bash
python scripts/memo_docx_cli.py extract-template exemplar.docx -o custom_tpl --name team_memo --json
python scripts/memo_docx_cli.py compile memo.md -o out.docx \
  --contract custom_tpl/team_memo.json \
  --reference-doc custom_tpl/team_memo.docx
```

## Mandatory verification gate

Both `compile` and `remediate` execute the 15-rule Schematron QA gate automatically and exit with code 2 on failure. Run standalone validation or visual inspection whenever you modify XML, styles, or dense tables.

```bash
python scripts/memo_docx_cli.py qa out.docx --preset monograph --strict --json
python scripts/memo_docx_cli.py qa clean.docx --preset monograph --original draft.docx --json
python scripts/memo_docx_cli.py render out.docx -o visual_out --preset monograph --dpi 150 --json
python scripts/memo_docx_cli.py diff-visual draft.docx clean.docx -o visual_diff --preset monograph --dpi 150 --json
```

Open every generated `page-*.png` or `compare-page-*.png` and inspect line breaks, equation widths, table column wrapping, and blank trailing pages before delivering the `.docx`.

### Recovery rules when checks fail

1. If `STYLE_DIRECT_FMT_RATIO` or `STYLE_REAL_HEADINGS` fails, move inline formatting into `word/styles.xml` and re-run `remediate`.
2. If `BOOKTABS_WIDTH_EXACT` fails, check whether the target contract matches the document's `PageGeometry` margins.
3. If `TEXT_ZERO_STRAY_MARKDOWN` fails, check for unmatched `$` or `**` tokens outside `SourceCode` and `VerbatimChar` runs.
4. If headless LibreOffice fails on Windows, verify `render.py` uses `soffice.com` with an isolated `-env:UserInstallation` profile, or pass `--renderer word-com` for an isolated Windows Word COM check.

## Reference manuals

Read these only when you need schema details or rule internals.

- [Style contracts and presets](./references/style-contracts.md)
- [OOXML and Schematron invariants](./references/ooxml-invariants.md)
- [Visual rendering and Docker CI](./references/visual-ci.md)
