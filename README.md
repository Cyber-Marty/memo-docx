# memo-docx

[![Visual CI](https://github.com/Cyber-Marty/memo-docx/actions/workflows/visual-ci.yml/badge.svg)](https://github.com/Cyber-Marty/memo-docx/actions/workflows/visual-ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-black.svg)](LICENSE)

> **English** | [**中文说明**](README.zh-CN.md)

**LaTeX typography discipline, lossless OOXML remediation, and 15 verification gates for Microsoft Word `.docx` pipelines and AI agents.**

AI coding agents write clean Markdown and LaTeX, yet technical reviews, quantitative briefings, and executive sign-offs still run in Microsoft Word because reviewers depend on inline comments and Tracked Changes. Naive Word exports produce fake bold headings that break the Navigation Pane, leak raw `**bold**` and `$...$` text, paste loud blue grid tables, and wipe out reviewer comments whenever a script regenerates the `.docx`.

`memo-docx` solves both halves of the Word problem as a CLI, Python library, and cross-agent Skill:

1. **Lossless in-place remediation**: unpacks an existing `.docx`, promotes headings, converts stray Markdown and LaTeX into native Word runs and editable Cambria Math OMML, normalizes tables to Booktabs geometry, preserves comments and embedded media, and optionally wraps every edit in native Word Tracked Changes via `--redline`.
2. **Verified compilation**: compiles Markdown, LaTeX equations, SHA-256 verified CSV metrics, high-DPI figures, and BibTeX references into style-driven `.docx` memos that pass 15 declarative OOXML rules before touching disk.

> Scope note: Built-in presets target engineering memos, quantitative research briefings, and technical documentation rather than publisher-specific journal submission templates.

## Visual Proof

### 1. In-Place Remediation of a Messy AI Draft

![Before and after memo-docx remediation on an AI inference postmortem](docs/images/before-after-en.png)

Measured `memo-docx qa --json` telemetry on [`examples/01-ai-draft-rescue/`](examples/01-ai-draft-rescue/messy_ai_draft.docx):

| OOXML Gate Metric | Messy AI Draft | After `memo-docx remediate` |
| :--- | :--- | :--- |
| Document structure | 3 bold Arial `Normal` fake headings, 0 outline levels | Centered borderless `Title` plus 2 real `Heading 1/2` outline levels |
| Pasted Markdown tokens | 5 raw `**bold**` and `*italic*` markers | 5 native `<w:b/>` and `<w:i/>` runs; `0.004**` p-value stars untouched |
| Math and currency | 2 raw LaTeX strings mixed with `$128/hr ($USD)` | 2 editable Cambria Math OMML equations; `$128/hr ($USD)` untouched |
| Direct run override ratio | `100.0%` inline font, size, and color overrides | `0.0%` direct overrides; typography driven by `word/styles.xml` |
| Table rules and width | Loud blue grid fills and narrow column drift | Booktabs horizontal rules aligned to exact `9184 dxa` content width |
| Collaboration metadata | 2 Staff Reviewer comments and 1 prior tracked edit | 100% preserved and verified against `--original` |
| 15-rule Schematron QA | Failed | **Passed with 0 errors and 0 warnings** |

### 2. Native Word Tracked Changes Opened in Desktop Microsoft Word

![Desktop Microsoft Word opening redlined.docx with Navigation Pane, Tracked Changes, and preserved comments](docs/images/word-redline-proof.png)

Running `memo-docx remediate messy_ai_draft.docx --redline` emits `106` native OOXML revisions across `w:ins`, `w:del`, `w:pPrChange`, `w:rPrChange`, `w:tblPrChange`, and `w:tcPrChange`. Reviewers open [`redlined.docx`](examples/01-ai-draft-rescue/redlined.docx) in Microsoft Word and accept or reject every typography, table, and equation edit alongside their original comment threads.

### 3. Data-Verified Compilation and Corporate Brand Extraction

![Compiled quant research briefing with 300-DPI chart and extracted Deep Navy corporate brand report](docs/images/showcase-gallery.png)

## Open the `.docx` Showcases Directly

Every directory under [`examples/`](examples/README.md) ships pre-built `.docx` files you can download and inspect in Microsoft Word right now:

| Showcase | Workflow | Ready-to-Open `.docx` | Highlights |
| :--- | :--- | :--- | :--- |
| [`01-ai-draft-rescue`](examples/01-ai-draft-rescue/) | `remediate` and `--redline` | [`messy_ai_draft.docx`](examples/01-ai-draft-rescue/messy_ai_draft.docx), [`clean.docx`](examples/01-ai-draft-rescue/clean.docx), [`redlined.docx`](examples/01-ai-draft-rescue/redlined.docx) | Pasted LLM `**bold**` and `$...$` math repaired in place; 2 Staff Reviewer comments and prior tracked edit kept intact. |
| [`02-quant-research-briefing`](examples/02-quant-research-briefing/) | `compile --toc --verify-hashes` | [`briefing.docx`](examples/02-quant-research-briefing/briefing.docx) | Zero-transcription SHA-256 CSV data binding, 300-DPI two-panel chart, numbered OMML equations, live `REF` and `TOC` fields, and BibTeX references. |
| [`03-corporate-brand-template`](examples/03-corporate-brand-template/) | `extract-template` + branded `compile` | [`branded_executive_memo.docx`](examples/03-corporate-brand-template/branded_executive_memo.docx) | Extracts Deep Navy `#1B365D` headings and Georgia typography from [`corporate_exemplar.docx`](examples/03-corporate-brand-template/corporate_exemplar.docx) into a reusable non-monochrome `StyleContract`. |

## Why `memo-docx` Instead of Ad-Hoc Scripts

| Capability | Raw `python-docx` Scripts | Plain `pandoc` CLI | Prompt-Only Docx Skills | `memo-docx` |
| :--- | :--- | :--- | :--- | :--- |
| Preserves existing Word comments, media, and prior edits | Rebuilds from `Document()` lose parts | Overwrites whole `.docx` | Varies by LLM run | Deterministic OPC unpack + `LOSSLESS_PRESERVATION` gate |
| Emits reviewable Word Tracked Changes | Manual XML assembly required | Not supported | Fragile hand-rolled XML | Built-in `--redline` with collision-free revision IDs |
| Converts raw `$...$` and `**bold**` inside existing `.docx` | Not built in | Requires full reconversion | Misses currency and p-values | Multi-run scanner protecting `$128/hr ($USD)` and `0.004**` |
| Zero-transcription CSV metrics with SHA-256 lock | Manual string formatting | External script needed | LLM copies numbers by hand | Built-in `{{csv:...}}`, `csv-table`, and `--verify-hashes` |
| Exact Booktabs geometry and corporate palette round-trip | Manual cell border loops | Default grid tables | Drift across runs | `StyleContract` presets plus `extract-template` and `--no-monochrome` |
| Pre-delivery verification | None | None | Manual inspection | 15-rule Schematron QA plus isolated PNG visual inspection |

## 30-Second Quickstart

Requires Python 3.11 or newer. `pypandoc-binary` bundles Pandoc 3.x automatically. Optional visual page rendering uses LibreOffice or Windows Word COM plus Poppler `pdftoppm`.

```bash
git clone https://github.com/Cyber-Marty/memo-docx.git
cd memo-docx
pip install .
memo-docx doctor --json
```

### Install as an Agent Skill

Install [`SKILL.md`](SKILL.md), [`references/`](references/style-contracts.md), and the self-bootstrapping CLI runner into Claude Code, Codex, Antigravity / `.agents`, or Hermes in one command:

```bash
memo-docx install-skill --target claude           # project .claude/skills/memo-docx
memo-docx install-skill --target agents --global  # user ~/.agents/skills/memo-docx
```

Supported `--target` values: `agents`, `claude`, `codex`, `hermes`, or any custom folder via `-o <dir>`.

### Scaffold and Compile a New Briefing

```bash
memo-docx init my-briefing --template research
memo-docx compile my-briefing/memo.md \
  --bibliography my-briefing/references.bib \
  --csl en-numeric \
  --toc \
  --verify-hashes my-briefing/hashes.json
```

Use `--preset brief` for compact 3 to 5 page handouts or `--csl zh-gbt7714` for Chinese GB/T 7714 citations.

### Rescue an Existing `.docx` Draft

```bash
# Clean monochrome remediation -> writes draft.remediated.docx
memo-docx remediate draft.docx

# Collaborative Tracked Changes mode -> writes draft.redline.docx
memo-docx remediate draft.docx --redline --author "memo-docx"

# Surgical mode: fix pasted ChatGPT math and **bold** only without touching corporate styles, margins, colors, or tables
memo-docx remediate corporate_draft.docx --surgical --redline
```

### Extract a Team or Corporate Template

```bash
memo-docx extract-template exemplar.docx -o team_tpl --name brand
memo-docx compile memo.md \
  --contract team_tpl/brand.json \
  --reference-doc team_tpl/brand.docx
```

### Visual Page Rendering and Before/After Diffs

```bash
memo-docx render briefing.docx -o visual_pages --dpi 150 --json
memo-docx diff-visual draft.docx draft.remediated.docx -o visual_diff --dpi 150 --json
```

## Repository Layout

```text
memo-docx/
├── SKILL.md                     # Agent Skill router (< 24 KB progressive disclosure)
├── scripts/memo_docx_cli.py     # Self-bootstrapping CLI helper for agent environments
├── memo_docx/                   # Core compiler, lossless remediator, 15-rule QA, renderer, scaffold
│   └── assets/                  # Bundled presets, Lua filter, CSL styles, and packaged skill copy
├── examples/                    # 3 real-world showcases with source inputs and pre-built .docx files
├── demo-compendium/             # Reproducible EN and ZH synthetic benchmark suite
├── references/                  # Style contract schema, OOXML rule catalog, and visual CI manual
├── docs/images/                 # 300-DPI Before/After, desktop Word redline, and gallery proofs
├── docker/                      # Reproducible Debian + LibreOffice + Poppler + metric-aliased fonts
└── tests/                       # Behavioral and adversarial regression test suite
```

## Local Verification

```bash
pip install -e ".[dev]"
ruff check memo_docx scripts examples demo-compendium tests
pytest
python examples/build_examples.py
python demo-compendium/run_demos.py --render
```

## License

[MIT](LICENSE)
