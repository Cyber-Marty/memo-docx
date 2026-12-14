<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/ui/hero-en-dark.svg">
  <source media="(prefers-color-scheme: light)" srcset="docs/ui/hero-en-light.svg">
  <img alt="memo-docx" src="docs/ui/hero-en-light.svg" width="560">
</picture>

<p>
  <a href="https://github.com/Cyber-Marty/memo-docx/actions/workflows/visual-ci.yml"><img src="https://img.shields.io/github/actions/workflow/status/Cyber-Marty/memo-docx/visual-ci.yml?branch=main&style=flat-square&label=CI%20%26%20Visual%20QA" alt="CI and Visual QA"></a>
  <img src="https://img.shields.io/badge/Python-3.10%2B-2563EB?style=flat-square&logo=python&logoColor=white" alt="Python 3.10+">
  <img src="https://img.shields.io/badge/Pandoc_3-Bundled-0D9488?style=flat-square" alt="Pandoc 3 Bundled">
  <a href="LICENSE"><img src="https://img.shields.io/badge/License-MIT-1F6FEB?style=flat-square" alt="MIT License"></a>
</p>

<p>
  <a href="#visual-proof">Visual proof</a> ·
  <a href="#works-with-coding-agents">Coding agents</a> ·
  <a href="#input-and-json-diagnostics">Input &amp; QA</a> ·
  <a href="#quickstart">Quickstart</a> ·
  <a href="#comparison">Comparison</a> ·
  <a href="README.zh-CN.md"><strong>简体中文</strong></a>
</p>

</div>

`memo-docx` fixes messy LLM `.docx` drafts in place without dropping reviewer comments, and writes Word Tracked Changes with `--redline`. It also compiles Markdown, SHA-256 verified CSV data, Cambria OMML equations, and BibTeX citations into `.docx` files checked by 15 OOXML rules.

```bash
uv tool install git+https://github.com/Cyber-Marty/memo-docx.git
uvx --from git+https://github.com/Cyber-Marty/memo-docx.git memo-docx remediate draft.docx --redline
```

## Visual proof

The images below are rendered at 300 DPI from the `.docx` files in [`examples/`](examples/README.md).

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/before-after-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/images/before-after-light.png">
  <img src="docs/images/before-after-light.png" alt="Before and after remediation of a messy AI Word draft" width="100%">
</picture>

Download and inspect in Word: input [`messy_ai_draft.docx`](examples/01-ai-draft-rescue/messy_ai_draft.docx?raw=1), clean output [`clean.docx`](examples/01-ai-draft-rescue/clean.docx?raw=1), and tracked changes [`redlined.docx`](examples/01-ai-draft-rescue/redlined.docx?raw=1).

## Works with coding agents

<div align="center">
<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/ui/works-with-en-dark.svg">
  <source media="(prefers-color-scheme: light)" srcset="docs/ui/works-with-en-light.svg">
  <img alt="Supported AI coding tools" src="docs/ui/works-with-en-light.svg" width="560">
</picture>
</div>

One `< 24 KB` skill file teaches coding agents the exact CLI flags, and `--json` returns rule IDs with repair hints so failed QA checks converge without trial-and-error XML edits.

```bash
memo-docx install-skill --target auto --global
```

<details>
<summary>All 11 named CLI targets and skill paths</summary>

| AI tool | CLI target flag | Project directory | Global directory (`--global`) |
| :--- | :--- | :--- | :--- |
| Auto-detect | `--target auto` | Every detected folder in `.` | Every detected folder in `~` |
| Claude Code | `--target claude` | `.claude/skills/memo-docx/` | `~/.claude/skills/memo-docx/` |
| OpenAI Codex | `--target codex` | `.codex/skills/memo-docx/` | `~/.codex/skills/memo-docx/` |
| Cursor | `--target cursor` | `.cursor/skills/memo-docx/` | `~/.cursor/skills/memo-docx/` |
| Gemini CLI | `--target gemini` | `.gemini/skills/memo-docx/` | `~/.gemini/skills/memo-docx/` |
| GitHub Copilot | `--target copilot` | `.github/skills/memo-docx/` | `~/.copilot/skills/memo-docx/` |
| Windsurf | `--target windsurf` | `.windsurf/skills/memo-docx/` | `~/.windsurf/skills/memo-docx/` |
| Cline | `--target cline` | `.cline/skills/memo-docx/` | `~/.cline/skills/memo-docx/` |
| Roo Code | `--target roo` | `.roo/skills/memo-docx/` | `~/.roo/skills/memo-docx/` |
| OpenCode | `--target opencode` | `.opencode/skills/memo-docx/` | `~/.opencode/skills/memo-docx/` |
| Hermes | `--target hermes` | `.hermes/skills/memo-docx/` | `~/.hermes/skills/memo-docx/` |
| Universal `.agents` | `--target agents` | `.agents/skills/memo-docx/` | `~/.agents/skills/memo-docx/` |

</details>

## Tracked changes in desktop Word

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/word-redline-proof-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/images/word-redline-proof-light.png">
  <img src="docs/images/word-redline-proof-light.png" alt="redlined.docx opened in desktop Microsoft Word showing Navigation Pane outline, OMML redlines, and preserved comments" width="100%">
</picture>

[`redlined.docx`](examples/01-ai-draft-rescue/redlined.docx?raw=1) emits 106 native `w:ins`, `w:del`, and `*PrChange` revisions while keeping both Staff SRE comment threads and the Navigation Pane outline intact.

```bash
memo-docx remediate examples/01-ai-draft-rescue/messy_ai_draft.docx --redline -o redlined.docx
```

## Input and JSON diagnostics

Inline CSV placeholders and `csv-table` blocks pull numbers straight from CSV files verified against `hashes.json`, while `$...$` and `$$ ... $$ {#eq:...}` compile to native Cambria OMML equations.

````markdown
Full-sample Sharpe rises from {{csv:data/walkforward_regimes.csv:regime=Benchmark:sharpe:num2}}
to {{csv:data/walkforward_regimes.csv:regime=Full_Sample:sharpe:num2}} under @eq:vol_scale:

$$ w_t^{\text{raw}} = \min\left(w_{\max}, \frac{\sigma^*}{\sqrt{252 \cdot \text{EWMA}_{\lambda}(r_{I_t}^2)}}\right) $$ {#eq:vol_scale}

```csv-table
source: data/walkforward_regimes.csv
id: tbl:regimes
caption: Out-of-sample regime attribution and risk-adjusted performance.
columns:
  - col: label
    header: Regime / Portfolio
  - col: sharpe
    header: Sharpe
    format: num2
```
````

When an input `.docx` fails a gate, `memo-docx qa --strict --json` emits exact rule counts and recovery hints for the next command.

```bash
memo-docx qa examples/01-ai-draft-rescue/messy_ai_draft.docx --strict --json
```

```json
{
  "passed": false,
  "stats": { "paragraphs": 7, "headings": 0, "errors": 6, "warnings": 0 },
  "hints": [
    "[STYLE_REAL_HEADINGS] Use real Heading 1-3 styles in Markdown/Word, or pass --no-headings on remediate to preserve manual heading sizes.",
    "[STYLE_DIRECT_FMT_RATIO] Move repeated inline font/size overrides into named paragraph styles, or run 'memo-docx remediate' to clean them.",
    "[MONOCHROME_ZERO_SHD] Pass --no-monochrome on remediate to keep background fills and highlights, or extract a non-monochrome contract.",
    "[MONOCHROME_ALL_BLACK] Pass --no-monochrome on remediate to keep document colors, or run 'memo-docx extract-template exemplar.docx -o tpl' to derive a color-preserving contract.",
    "[TEXT_ZERO_STRAY_MARKDOWN] Check for unmatched $/$$/** tokens or unsupported LaTeX macros (or pass --no-latex on remediate).",
    "[BOOKTABS_RULES] Pass --no-tables on remediate to preserve custom table borders, or normalize tables to Booktabs."
  ]
}
```

## Quickstart

`pypandoc-binary` bundles Pandoc 3.x, so `compile`, `remediate`, `qa`, `extract-template`, `hash`, `init`, and `install-skill` run with no external system binaries.

### 1. Remediate an existing Word draft

```bash
memo-docx remediate draft.docx --redline -o draft_redlined.docx
memo-docx remediate board_update.docx --surgical --redline -o board_redlined.docx
```

Pass `--surgical` to convert only pasted `**bold**` and `$...$` math while keeping existing styles, page margins, colors, headings, and tables unchanged.

### 2. Scaffold and compile Markdown with CSV and BibTeX

```bash
memo-docx init my-briefing --template research
memo-docx compile my-briefing/memo.md --bibliography my-briefing/references.bib --csl en-numeric --toc --verify-hashes my-briefing/hashes.json
```

Built-in templates are `research`, `zh-research`, and `incident`. Built-in CSL aliases are `en-numeric`, `en-author-date`, and `zh-gbt7714`.

### 3. Extract a corporate template and run a visual diff

```bash
memo-docx extract-template corporate_exemplar.docx -o brand_tpl --name corp
memo-docx compile memo.md --contract brand_tpl/corp.json --reference-doc brand_tpl/corp.docx

memo-docx doctor
memo-docx diff-visual draft.docx draft_redlined.docx -o visual_diff/
```

`render` and `diff-visual` require LibreOffice plus Poppler (`pdftoppm`), or desktop Microsoft Word on Windows.

## Bilingual and corporate examples

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/showcase-gallery-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/images/showcase-gallery-light.png">
  <img src="docs/images/showcase-gallery-light.png" alt="Walk-forward quant research briefing and corporate brand round-trip examples" width="100%">
</picture>

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/zh-and-surgical-proof-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/images/zh-and-surgical-proof-light.png">
  <img src="docs/images/zh-and-surgical-proof-light.png" alt="Surgical corporate redline and Chinese GB/T 7714 execution specification examples" width="100%">
</picture>

Files to inspect in Word:

- Quant research briefing compiled from [`memo.md`](examples/02-quant-research-briefing/memo.md) and [`hashes.json`](examples/02-quant-research-briefing/hashes.json): [`briefing.docx`](examples/02-quant-research-briefing/briefing.docx?raw=1).
- Corporate brand extraction from [`corporate_exemplar.docx`](examples/03-corporate-brand-template/corporate_exemplar.docx?raw=1): [`branded_executive_memo.docx`](examples/03-corporate-brand-template/branded_executive_memo.docx?raw=1).
- Surgical corporate patch from [`corporate_board_draft.docx`](examples/03-corporate-brand-template/corporate_board_draft.docx?raw=1): [`surgical_board_redline.docx`](examples/03-corporate-brand-template/surgical_board_redline.docx?raw=1).
- Chinese GB/T 7714 specification compiled from [`memo.md`](examples/04-zh-quant-execution-spec/memo.md): [`vwap_execution_spec.docx`](examples/04-zh-quant-execution-spec/vwap_execution_spec.docx?raw=1).
- Chinese surgical redline from [`zh_messy_draft.docx`](examples/04-zh-quant-execution-spec/zh_messy_draft.docx?raw=1): [`zh_surgical_redline.docx`](examples/04-zh-quant-execution-spec/zh_surgical_redline.docx?raw=1).

## Comparison

| Capability | `memo-docx` | Ad-hoc agent `.docx` scripts | Raw Pandoc | LaTeX / Typst |
| :--- | :--- | :--- | :--- | :--- |
| Comments and embedded media | Preserved via in-place OPC patching | Fragile XML edits per run | Overwrites existing `.docx` | No `.docx` output |
| Word Tracked Changes | Native `w:ins` and `w:del` via `--redline` | Manual XML construction | Unsupported | PDF diff only |
| Navigation Pane outline | `Title` stays out of `Heading 1-3` | Often flat bold `Normal` text | `Title` enters outline | PDF bookmarks only |
| CSV data integrity | SHA-256 verified inline and table binding | LLM copies digits by hand | Manual copy and paste | External scripts |
| Math and currency safety | Native Cambria OMML with literal `$128/hr` and `0.004**` | Raw `$...$` or regex collisions | Compile only | Native math, no `.docx` |
| Delivery quality gate | 15 OOXML checks with JSON repair hints | Visual spot check | None | Compiler log only |

<details>
<summary>Repository layout and verification suite</summary>

- [`SKILL.md`](SKILL.md) and [`references/style-contracts.md`](references/style-contracts.md) hold the `< 24 KB` agent skill, style contract schema, and OOXML gate catalog.
- [`memo_docx/cli.py`](memo_docx/cli.py) implements compilation, OOXML post-processing, remediation, template extraction, QA rules, scaffolding, and isolated rendering.
- [`examples/README.md`](examples/README.md) and [`demo-compendium/en-ml-eval/memo.md`](demo-compendium/en-ml-eval/memo.md) contain the four example suites and bilingual regression monographs.
- [`scripts/build_readme_svgs.py`](scripts/build_readme_svgs.py) and [`tests/test_qa.py`](tests/test_qa.py) hold the deterministic SVG generator and `pytest` regression suite.

```bash
git clone https://github.com/Cyber-Marty/memo-docx.git
cd memo-docx
uv sync --extra dev
uv run pytest
uv run python examples/build_examples.py
```

</details>

## License

Released under the [MIT License](LICENSE).
