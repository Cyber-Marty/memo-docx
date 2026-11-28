# memo-docx

[![Visual CI](https://github.com/Cyber-Marty/memo-docx/actions/workflows/visual-ci.yml/badge.svg)](https://github.com/Cyber-Marty/memo-docx/actions/workflows/visual-ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-black.svg)](LICENSE)

> **English** | [**中文说明**](README.zh-CN.md)

**Academic-grade Word (`.docx`) compiler, lossless OOXML remediator, and visual QA toolchain for research memos and technical briefings.**

Offline technical reviews, model specifications, and research briefings still happen in Microsoft Word because reviewers rely on inline comments and Tracked Changes. `memo-docx` brings LaTeX typography discipline and 15 OOXML verification gates to `.docx` without forcing collaborators off Word.

> Scope note. `memo-docx` targets offline research memos, technical specifications, and study notes. It does not claim publisher-approved journal submission templates. All demo figures below use synthetic data from [`demo-compendium/`](demo-compendium/en-ml-eval/memo.md).

## Visual Proof

### In-place remediation (`remediate`)

![Before and after memo-docx remediation on a synthetic ML evaluation memo](docs/images/before-after-en.png)

Live `memo-docx qa --json` output on the synthetic `en-ml-eval` demo (`ugly_baseline.docx` vs `remediated.docx`):

| OOXML Gate Metric | Ugly AI Draft (`ugly_baseline.docx`) | After `memo-docx remediate` |
| :--- | :--- | :--- |
| Real Word headings (`w:outlineLvl`) | `0` (3 bold oversized `Normal` fake headings) | **`3`** (`Heading 1/2` outline active) |
| Native OMML equations (`m:oMath`) | `0` (3 unparsed raw LaTeX tokens) | **`2`** (inline + display OMML, `$0.04` untouched) |
| Direct run override ratio | `100.0%` (`6/6` body paragraphs) | **`0.0%`** (style-driven typography) |
| Table borders & width (`BOOKTABS_*`) | `8` rule errors, `544 dxa` width drift | **`0` errors**, exact `9184 dxa` content width |
| Monochrome shading (`<w:shd>` in `document.xml`) | `26` colored fills | **`0`** (pure `#000000` monochrome) |
| Preserved `word/comments.xml` | `1` comment (`LeadReviewer`) | **`1` intact** (verified by `--original`) |
| Total QA errors (`15` rules) | **`9` errors (`passed: false`)** | **`0` errors (`passed: true`)** |

### Real Microsoft Word opening `--redline` output

![Real Microsoft Word opening remediated_redline.docx showing Navigation Pane, Track Changes redlines, and preserved LeadReviewer comment](docs/images/word-redline-proof.png)

Passing `--redline` wraps remediation edits in native OOXML Tracked Changes (`w:ins`, `w:del`, `w:pPrChange`, `w:rPrChange`). In the capture above, desktop Microsoft Word opens `remediated_redline.docx` with `65` reviewable revisions, real Navigation Pane headings, inline raw-LaTeX-to-OMML diffs, and the original `LeadReviewer` comment anchored in place.

## What it does

- **Mode 1 (`compile`)**. Compiles Markdown, LaTeX math, SHA-256 verified CSV tables and inline metrics, and BibTeX references into an editable `.docx` via Pandoc 3, `texmath`, a custom Lua filter, and lightweight CSL (`en-numeric`, `en-author-date`, `zh-gbt7714`).
- **Mode 2 (`remediate`)**. Unpacks an existing messy `.docx` archive, promotes bold oversized `Normal` pseudo-headings onto real `Heading 1/2/3` styles, converts raw `$...$` and `$$...$$` LaTeX into native Word OMML without touching currency strings (`$0.04`, `$100`), normalizes tables to Booktabs rules, and keeps `word/comments.xml`, media, and prior tracked changes intact. Add `--redline` to emit Word Tracked Changes.
- **Pure-monochrome presets and template extraction (`extract-template`)**. Ships `monograph` (10.5 pt A4 full specification) and `brief` (8.8 pt dense 3 to 5 page briefing), plus an extractor that derives a `StyleContract` JSON and clean `reference.docx` from your own `.docx`.
- **15-rule Schematron OOXML gate (`qa`)**. Blocks empty OMML slots, raw LaTeX leaks, stray Markdown tokens, missing `w:outlineLvl`, runaway direct formatting, non-Booktabs borders, table-width drift, missing `<w:updateFields w:val="true"/>`, and lost comments or media.
- **Isolated visual rendering and diff (`render`, `diff-visual`)**. Renders `.docx` through isolated LibreOffice profiles (`soffice.com` plus a temporary `-env:UserInstallation` directory on Windows to avoid `0xe06d7363` profile-lock crashes) or optional isolated Windows Word COM (`DispatchEx`), detects blank pages and margin overflow, and builds side-by-side Before/After PNG cards.

## Install

Requires Python 3.11 or newer. `pypandoc-binary` bundles Pandoc 3.x automatically. Visual rendering requires LibreOffice and Poppler (`pdftoppm`), or Docker.

```bash
git clone https://github.com/Cyber-Marty/memo-docx.git
cd memo-docx
python -m venv .venv
# Activate .venv for your shell.
pip install -e ".[dev]"
memo-docx doctor --json
```

### Install as an Agent Skill

[`SKILL.md`](SKILL.md) at the repository root follows the Agent Skills progressive-disclosure specification. Copy or link the repository directory into your agent's skill folder (`.claude/skills/memo-docx/`, `.agents/skills/memo-docx/`, or `~/.hermes/skills/memo-docx/`).

## Quick start

### Compile a Markdown + CSV + BibTeX memo

```bash
memo-docx compile demo-compendium/en-ml-eval/memo.md \
  -o out/en_monograph.docx \
  --preset monograph \
  --bibliography demo-compendium/en-ml-eval/references.bib \
  --csl en-numeric \
  --header-title "Deterministic Verification Gates" \
  --toc \
  --verify-hashes demo-compendium/en-ml-eval/hashes.json \
  --json
```

### Remediate an existing messy `.docx` (with optional `--redline`)

```bash
memo-docx remediate draft.docx -o clean.docx --preset monograph --json
memo-docx remediate draft.docx -o redlined.docx --preset monograph --redline --author "Reviewer" --json
```

### Run the reproducible EN and ZH demo compendiums

```bash
python demo-compendium/run_demos.py --render --out-dir demo-compendium/out
```

This builds both synthetic compendiums ([en-ml-eval](demo-compendium/en-ml-eval/memo.md) and [zh-macro-factor](demo-compendium/zh-macro-factor/memo.md)) across `monograph`, `brief`, `remediate`, `--redline`, and `extract-template`, validates every output against strict QA, and renders Before/After visual comparison PNGs.

## Repository layout

```text
memo-docx/
├── SKILL.md                     # Agent skill router (progressive disclosure)
├── scripts/memo_docx_cli.py     # Thin skill CLI entrypoint
├── memo_docx/                   # Typed models, OOXML primitives, compile, remediate, qa, render, cli
├── assets/
│   ├── presets/                 # monograph & brief StyleContract JSON + reference .docx files
│   ├── filters/academic.lua     # Pandoc Lua filter for equations, captions, and cross-refs
│   └── csl/                     # en-numeric, en-author-date, and zh-gbt7714 CSL 1.0.2 styles
├── docs/images/                 # Verified Before/After and desktop Word --redline captures
├── references/                  # Style contracts, OOXML invariants, and visual CI manuals
├── demo-compendium/             # Public synthetic EN and ZH reproducible demos
├── docker/                      # Debian + LibreOffice + Poppler + open metric-compatible font stack
├── .github/workflows/           # Automated lint, pytest, and visual diff CI
└── tests/                       # Behavioral pytest suite
```

## Verify locally

```bash
ruff check memo_docx scripts demo-compendium tests
pytest
```

## License

[MIT](LICENSE)
