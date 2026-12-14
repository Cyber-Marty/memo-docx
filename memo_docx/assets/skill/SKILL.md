---
name: memo-docx
description: >-
  Compile Markdown, LaTeX equations, SHA-256 verified CSV data, figures, and BibTeX
  into publication-clean Word (.docx) technical memos and research briefings, or
  losslessly remediate existing messy .docx drafts in place while preserving Word
  comments, embedded images, brand colors, and Tracked Changes (--redline). Use
  whenever the user asks to generate, format, clean up, redline, or visually verify
  a .docx report, research memo, quantitative briefing, postmortem, or corporate
  Word template.
---

# memo-docx

Deterministic Word `.docx` compiler, lossless OOXML remediator, and 15-rule Schematron plus visual QA toolchain for technical specifications, quantitative briefings, and collaborative Word drafts. Built-in presets target internal memos and research briefings rather than publisher-specific journal submission templates.

## 1. Environment Check and Invocation

Run `doctor` once before building or editing documents:

```bash
memo-docx doctor --json
```

If `memo-docx` is not on the shell `PATH`, run the self-bootstrapping helper bundled in this skill directory instead:

```bash
python <skill-dir>/scripts/memo_docx_cli.py doctor --json
```

Check two fields in the JSON output:

- `ready_for_compile`: confirms Python dependencies and Pandoc 3 are ready for `init`, `compile`, `remediate`, `extract-template`, and `qa`.
- `ready_for_visual_ci`: confirms LibreOffice or Windows Word COM plus Poppler `pdftoppm` are ready for `render` and `diff-visual`.

## 2. Mode Decision Matrix

Select the workflow that matches the user's starting artifact and constraints:

| Starting artifact and goal | Command | Key flags |
| --- | --- | --- |
| Start a new memo project from scratch | `memo-docx init <dir>` | `--template research`, `zh-research`, or `incident` |
| Freeze CSV SHA-256 digests into `hashes.json` | `memo-docx hash data/ -o hashes.json` | `--base-dir <dir>`, `--prefix-len 16` |
| Compile Markdown, CSV metrics, figures, and equations into `.docx` | `memo-docx compile memo.md` | `-o out.docx`, `--preset monograph` or `brief`, `--toc`, `--bibliography refs.bib`, `--csl`, `--verify-hashes hashes.json` |
| Clean up an existing messy `.docx` into pure monochrome academic style | `memo-docx remediate draft.docx` | `-o clean.docx`, `--preset monograph`, `--redline --author "memo-docx"` |
| Fix pasted LLM `**bold**` and `$...$` math only without touching corporate styles, margins, colors, headings, or tables | `memo-docx remediate draft.docx --surgical` | `--surgical`, optional `--redline --author "memo-docx"` |
| Clean up fonts or headings in a colored `.docx` while keeping brand colors | `memo-docx remediate draft.docx --no-monochrome` | `--no-monochrome`, optional `--no-tables` or `--no-headings`, optional `--redline` |
| Reuse a styled corporate or team `.docx` template for new Markdown memos | `memo-docx extract-template exemplar.docx -o tpl --name brand` | Pass `--contract tpl/brand.json --reference-doc tpl/brand.docx` to `compile` |

When `-o` is omitted, `compile` writes `<input_stem>.docx` and `remediate` writes `<input_stem>.remediated.docx` or `<input_stem>.redline.docx`.

## 3. Compiling From Markdown, CSV, Figures, and BibTeX

Choose `monograph` for standard A4 technical specifications at 10.5 pt body text, or `brief` for high-density 3 to 5 page handouts at 8.8 pt body text.

```bash
memo-docx compile memo.md -o briefing.docx \
  --preset monograph \
  --bibliography references.bib \
  --csl en-numeric \
  --header-title "Running Header Title" \
  --toc \
  --verify-hashes hashes.json \
  --json
```

Built-in `--csl` choices:

- `en-numeric`: English numbered citations `[1]`
- `en-author-date`: English author-year citations
- `zh-gbt7714`: Chinese GB/T 7714 numbered citations `[1]`

### Markdown and Data-Binding Rules

1. **YAML frontmatter and section numbering**: set `title`, `subtitle`, `author`, `date`, and `abstract` at the top of `memo.md`, or use `::: {.memo-meta}` and `::: {.abstract}` blocks in the body. Number headings explicitly when numbered sections are desired, such as `# 1. Methodology` and `## 1.1 Data Pipeline`. Documents with Chinese titles or headings automatically enable `zh-CN` punctuation line-breaking and place the bordered `摘要：` box above `目录`.
2. **Zero-transcription inline CSV metrics**: pull numbers directly from CSV files instead of typing literals by hand:
   ```markdown
   Sharpe improved to {{csv:data/metrics.csv:regime=Full_Sample:sharpe:num2}}
   while drawdown stayed at {{csv:data/metrics.csv:regime=Full_Sample:max_dd:pct1}}.
   ```
   Row selectors accept a 0-based row index such as `0` or key-value filters such as `split=test,model=guarded`. Formatters: `raw`, `int`, `num1`, `num2`, `num3`, `signed_num2`, `pct0`, `pct1`, `pct2`, `signed_pct2`, `pct_raw2`.
3. **Booktabs CSV tables**: embed `csv-table` blocks using either per-column mappings or flat lists, and identify tables with either `id:` or `label:`. Quote any YAML string containing a colon:
   ````markdown
   ```csv-table
   source: data/metrics.csv
   id: tbl:metrics
   caption: "Out-of-sample performance summary."
   note: "All figures evaluated strictly out of sample."
   columns:
     - col: label
       header: Strategy
     - col: sharpe
       header: Sharpe
       format: num2
     - col: max_dd
       header: Max Drawdown
       format: pct1
   ```
   ````
4. **Figures, numbered equations, citations, and native `REF` cross-references**:
   - Attach `{#eq:name}` after display math: `$$ y_t = \alpha + \beta x_t $$ {#eq:name}`.
   - Attach `{#fig:name width=15.2cm}` to figures, for example `![Out-of-sample trajectory.](examples/02-quant-research-briefing/figures/equity_drawdown.png){#fig:name width=15.2cm}`. Keep width at or below `16.0cm` on A4 presets so figures never bleed into page margins.
   - Reference anchors with `@eq:name`, `@tbl:name`, and `@fig:name`. English memos emit `Eq. (1)`, `Table 1`, and `Figure 1`; Chinese memos automatically emit `式 (1)`, `表 1`, and `图 1`, and deduplicate preceding nouns such as `Table @tbl:name` or `如表 @tbl:name`.
   - Cite BibTeX entries with `[@citekey]` or `[@key1; @key2]` and place `# References` or `# 参考文献` as the final heading in `memo.md`.
5. **SHA-256 hash manifest**: generate `hashes.json` relative to `memo.md`'s directory with one command before compiling with `--verify-hashes hashes.json`:
   ```bash
   memo-docx hash data/ -o hashes.json
   ```
   The manifest maps relative POSIX CSV paths to 16-to-64-char SHA-256 hex prefixes, for example `{"data/metrics.csv": "2a754c505af60a7d"}`.

## 4. Lossless Remediation of Existing `.docx` Drafts

Never recreate a collaborator's `.docx` from scratch with `python-docx` `Document()`, because doing so destroys `word/comments.xml`, comment anchor ranges, embedded media, footnotes, and prior revision history. Always patch in place with `remediate`:

```bash
# Standard monochrome cleanup
memo-docx remediate messy.docx -o clean.docx --preset monograph --json

# Collaborative review mode with native Word Tracked Changes
memo-docx remediate messy.docx -o redlined.docx --preset monograph --redline --author "memo-docx" --json
```

### Surgical and Selective Preservation Flags for Corporate Drafts

By default, `remediate` enforces the target preset's monochrome palette, promotes pseudo-headings, converts raw `$...$` LaTeX plus stray `**bold**` and `*italic*` Markdown, and normalizes data tables to Booktabs. Use surgical or selective flags when working on branded corporate files:

- `--surgical`: fixes pasted `$...$` LaTeX and `**bold**` or `*italic*` Markdown only while leaving `word/styles.xml`, page margins, headings, colors, cell fills, and tables untouched. Converted OMML equations inherit the surrounding run color automatically.
- `--no-monochrome`: keeps all brand text colors, heading colors, cell shading fills, and highlights intact, and derives page margins and base fonts from the input `.docx` unless `--preset` or `--contract` is passed explicitly.
- `--no-tables`: leaves existing custom table borders, widths, and shading untouched.
- `--no-headings`: skips promoting bold oversized `Normal` paragraphs into `Heading 1-3` or `Title`.
- `--no-latex`: skips converting `$...$` LaTeX and `**bold**` or `*italic*` Markdown tokens in text runs.

Currency values such as `$0.04`, `$128/hr ($USD)`, and statistical significance stars such as `0.004**` remain literal text automatically.

## 5. Verification and Visual Inspection Loop

Every `compile` and `remediate` command runs the 15-rule OOXML Schematron validator automatically, including `LOSSLESS_PRESERVATION` against the input archive on `remediate`, and exits with code `2` plus recovery hints if any rule fails.

For final delivery:

1. Run standalone QA with matching preservation flags if you want an independent report:
   ```bash
   memo-docx qa out.docx --preset monograph --strict --json
   memo-docx qa redlined.docx --original draft.docx --surgical --strict --json
   ```
   `qa` accepts the same `--surgical`, `--no-monochrome`, `--no-tables`, `--no-headings`, and `--no-latex` flags as `remediate`.
2. When `ready_for_visual_ci` is `true`, render pages or a side-by-side before/after comparison and inspect every generated `page-*.png` or `compare-page-*.png` directly:
   ```bash
   memo-docx render out.docx -o visual_check --dpi 150 --json
   memo-docx diff-visual draft.docx redlined.docx -o visual_diff --dpi 150 --json
   ```
   Check for awkward page breaks, clipped figure labels, over-wide equations, or narrow wrapped table headers, and adjust column headers or figure `width=...cm` before delivering the `.docx`.

## 6. Reference Manuals

Load these files only when inspecting contract fields, specific QA rule IDs, or renderer internals:

- [Style contracts, CSV schemas, and presets](./references/style-contracts.md)
- [15-rule OOXML and Schematron catalog](./references/ooxml-invariants.md)
- [Visual rendering and Docker CI](./references/visual-ci.md)
