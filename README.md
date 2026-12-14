<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/ui/hero-en-dark.svg">
  <source media="(prefers-color-scheme: light)" srcset="docs/ui/hero-en-light.svg">
  <img alt="memo-docx hero banner" src="docs/ui/hero-en-light.svg" width="100%">
</picture>

<p>
  <a href="https://github.com/Cyber-Marty/memo-docx/actions/workflows/visual-ci.yml"><img src="https://img.shields.io/github/actions/workflow/status/Cyber-Marty/memo-docx/visual-ci.yml?branch=main&style=flat-square&label=CI%20%26%20Visual%20QA" alt="CI and Visual QA"></a>
  <img src="https://img.shields.io/badge/Python-3.10%2B-2563EB?style=flat-square&logo=python&logoColor=white" alt="Python 3.10+">
  <img src="https://img.shields.io/badge/Pandoc_3-Bundled-0D9488?style=flat-square" alt="Pandoc 3 Bundled">
  <img src="https://img.shields.io/badge/Agent_Harnesses-11%2B-7C3AED?style=flat-square" alt="11+ Agent Harnesses">
  <a href="LICENSE"><img src="https://img.shields.io/badge/License-MIT-1F6FEB?style=flat-square" alt="MIT License"></a>
</p>

<p>
  <a href="#visual-proof">Visual Proof</a> ·
  <a href="#works-with-your-agent-harness">Agent Harnesses</a> ·
  <a href="#quickstart">Quickstart</a> ·
  <a href="#architecture-at-a-glance">Architecture</a> ·
  <a href="#why-memo-docx">Why memo-docx</a> ·
  <a href="README.zh-CN.md"><strong>简体中文</strong></a>
</p>

</div>

Enterprise workflows still run on **Microsoft Word** because legal, risk, and engineering leads rely on **inline comments** and **Tracked Changes**. `memo-docx` rescues messy LLM `.docx` drafts in place without losing a single comment, and compiles SHA-256 verified CSV metrics, Cambria OMML equations, and Booktabs tables into publication-grade `.docx` files.

```bash
uv tool install git+https://github.com/Cyber-Marty/memo-docx.git
memo-docx install-skill --target auto --global

# Zero-install one-liner on any existing Word draft (pipx / pip inside a venv also work)
uvx --from git+https://github.com/Cyber-Marty/memo-docx.git memo-docx remediate draft.docx --redline
```

## Visual Proof

Every card below is rendered at 300 DPI from live `.docx` files committed in [`examples/`](examples/README.md). Click any `.docx` link below an image to download and inspect it directly in desktop Microsoft Word.

### 1. Rescue Messy AI Word Drafts Without Losing Comments

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/before-after-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/images/before-after-light.png">
  <img src="docs/images/before-after-light.png" alt="Before and after remediation of a messy AI Word draft" width="100%">
</picture>

**Download & open in Word**: Input [`messy_ai_draft.docx`](examples/01-ai-draft-rescue/messy_ai_draft.docx?raw=1) · Clean output [`clean.docx`](examples/01-ai-draft-rescue/clean.docx?raw=1) · Tracked Changes [`redlined.docx`](examples/01-ai-draft-rescue/redlined.docx?raw=1)

```bash
memo-docx remediate examples/01-ai-draft-rescue/messy_ai_draft.docx -o clean.docx
```

### 2. Native Word Tracked Changes Opened in Desktop Microsoft Word

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/word-redline-proof-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/images/word-redline-proof-light.png">
  <img src="docs/images/word-redline-proof-light.png" alt="redlined.docx opened in desktop Microsoft Word showing clean Navigation Pane, OMML redlines, and preserved reviewer comments" width="100%">
</picture>

**Download & review in Word**: [`redlined.docx`](examples/01-ai-draft-rescue/redlined.docx?raw=1) emits 106 native `w:ins`, `w:del`, and `*PrChange` edits while keeping both Staff SRE comment threads and the Navigation Pane outline clean.

```bash
memo-docx remediate examples/01-ai-draft-rescue/messy_ai_draft.docx --redline -o redlined.docx
```

### 3. Compile From SHA-256 Verified Data or Match Your Corporate Brand

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/showcase-gallery-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/images/showcase-gallery-light.png">
  <img src="docs/images/showcase-gallery-light.png" alt="Walk-forward quant research briefing and corporate brand round-trip showcase" width="100%">
</picture>

**Download & open in Word**:
- **02 · Quant Research Briefing**: Source [`memo.md`](examples/02-quant-research-briefing/memo.md) + [`hashes.json`](examples/02-quant-research-briefing/hashes.json) -> Output [`briefing.docx`](examples/02-quant-research-briefing/briefing.docx?raw=1)
- **03 · Corporate Brand Round-Trip**: Exemplar [`corporate_exemplar.docx`](examples/03-corporate-brand-template/corporate_exemplar.docx?raw=1) -> Branded output [`branded_executive_memo.docx`](examples/03-corporate-brand-template/branded_executive_memo.docx?raw=1)

```bash
memo-docx compile examples/02-quant-research-briefing/memo.md --bibliography examples/02-quant-research-briefing/references.bib --csl en-numeric --toc --verify-hashes examples/02-quant-research-briefing/hashes.json -o briefing.docx
```

### 4. Zero-Drift Surgical Redlines & Bilingual CJK Typography

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/zh-and-surgical-proof-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/images/zh-and-surgical-proof-light.png">
  <img src="docs/images/zh-and-surgical-proof-light.png" alt="Surgical corporate redline and Chinese GB/T 7714 execution specification showcase" width="100%">
</picture>

**Download & open in Word**:
- **03B · Surgical Corporate Patch**: Before [`corporate_board_draft.docx`](examples/03-corporate-brand-template/corporate_board_draft.docx?raw=1) -> After [`surgical_board_redline.docx`](examples/03-corporate-brand-template/surgical_board_redline.docx?raw=1)
- **04 · Chinese VWAP Specification**: Compiled [`vwap_execution_spec.docx`](examples/04-zh-quant-execution-spec/vwap_execution_spec.docx?raw=1) · Surgical Chinese redline [`zh_messy_draft.docx`](examples/04-zh-quant-execution-spec/zh_messy_draft.docx?raw=1) -> [`zh_surgical_redline.docx`](examples/04-zh-quant-execution-spec/zh_surgical_redline.docx?raw=1)

```bash
memo-docx remediate examples/03-corporate-brand-template/corporate_board_draft.docx --surgical --redline -o surgical_board_redline.docx
```

## Works With Your Agent Harness

<div align="center">
<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/ui/agent-dock-en-dark.svg">
  <source media="(prefers-color-scheme: light)" srcset="docs/ui/agent-dock-en-light.svg">
  <img alt="Supported AI agents and harnesses" src="docs/ui/agent-dock-en-light.svg" width="100%">
</picture>
</div>

Unlike ad-hoc agent scripts that write raw XML by trial and error, `memo-docx` gives coding agents a deterministic compiler and a **self-healing JSON feedback loop**: when a QA gate fails, `--json` emits exact rule IDs plus actionable repair `hints` so Claude Code, Codex, or Cursor fixes the root cause in one turn.

```bash
# Install the < 24 KB skill bundle into every detected agent harness in ~ or your repo
memo-docx install-skill --target auto --global

# Structured JSON diagnostics + deterministic repair hints for autonomous agent loops
memo-docx qa draft.docx --strict --json
```

<details>
<summary><strong>View all 11 named harness targets &amp; skill installation paths</strong></summary>

| Agent / Harness | CLI Target Flag | Project Skill Directory | Global Skill Directory (`--global`) |
| :--- | :--- | :--- | :--- |
| **Auto-Detect All** | `--target auto` | Every detected harness folder in `.` | Every detected harness folder in `~` |
| **Claude Code** | `--target claude` | `.claude/skills/memo-docx/` | `~/.claude/skills/memo-docx/` |
| **OpenAI Codex** | `--target codex` | `.codex/skills/memo-docx/` | `~/.codex/skills/memo-docx/` |
| **Cursor** | `--target cursor` | `.cursor/skills/memo-docx/` | `~/.cursor/skills/memo-docx/` |
| **Gemini CLI** | `--target gemini` | `.gemini/skills/memo-docx/` | `~/.gemini/skills/memo-docx/` |
| **GitHub Copilot** | `--target copilot` | `.github/skills/memo-docx/` | `~/.copilot/skills/memo-docx/` |
| **Windsurf** | `--target windsurf` | `.windsurf/skills/memo-docx/` | `~/.windsurf/skills/memo-docx/` |
| **Cline** | `--target cline` | `.cline/skills/memo-docx/` | `~/.cline/skills/memo-docx/` |
| **Roo Code** | `--target roo` | `.roo/skills/memo-docx/` | `~/.roo/skills/memo-docx/` |
| **OpenCode** | `--target opencode` | `.opencode/skills/memo-docx/` | `~/.opencode/skills/memo-docx/` |
| **Hermes** | `--target hermes` | `.hermes/skills/memo-docx/` | `~/.hermes/skills/memo-docx/` |
| **Universal `.agents`** | `--target agents` | `.agents/skills/memo-docx/` | `~/.agents/skills/memo-docx/` |

</details>

## Quickstart

`pypandoc-binary` bundles Pandoc 3.x out of the box, so `compile`, `remediate`, `qa`, `extract-template`, `hash`, `init`, and `install-skill` require **zero external system binaries**.

### Step 1: Fix Any Existing Word Draft in 5 Seconds

```bash
# Full academic remediation with reviewable Word Tracked Changes
memo-docx remediate draft.docx --redline -o draft_redlined.docx

# Surgical corporate mode: convert pasted **bold** and $...$ math only, zero layout or color drift
memo-docx remediate board_update.docx --surgical --redline -o board_redlined.docx
```

### Step 2: Scaffold & Compile a SHA-256 Verified Report

```bash
# Scaffold a starter project (templates: research, zh-research, incident)
memo-docx init my-briefing --template research

# Compile Markdown + SHA-256 verified CSVs + BibTeX into a QA-gated .docx
memo-docx compile my-briefing/memo.md --bibliography my-briefing/references.bib --csl en-numeric --toc --verify-hashes my-briefing/hashes.json
```

### Step 3: Clone Corporate Templates & Run Visual Page Diffs

```bash
# Extract a non-monochrome StyleContract + reference.docx from any corporate exemplar
memo-docx extract-template corporate_exemplar.docx -o brand_tpl --name corp
memo-docx compile memo.md --contract brand_tpl/corp.json --reference-doc brand_tpl/corp.docx

# Optional 300-DPI visual page rendering & side-by-side diff (requires LibreOffice + Poppler, or Word on Windows)
memo-docx doctor
memo-docx diff-visual draft.docx draft_redlined.docx -o visual_diff/
```

## Architecture at a Glance

<div align="center">
<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/ui/bento-en-dark.svg">
  <source media="(prefers-color-scheme: light)" srcset="docs/ui/bento-en-light.svg">
  <img alt="memo-docx architecture capabilities" src="docs/ui/bento-en-light.svg" width="100%">
</picture>
</div>

## Why memo-docx

| Capability | `memo-docx` | Generic Agent Docx Skills | Raw Pandoc | LaTeX / Typst |
| :--- | :--- | :--- | :--- | :--- |
| **Reviewer comments & media** | **100% preserved** via in-place OPC patching | Fragile ad-hoc XML edits per turn | Overwrites existing `.docx` | Not Word-compatible |
| **Native Word Tracked Changes** | **1-click Accept/Reject** via `--redline` & `--surgical` | Manual XML scripting required | Unsupported | PDF diff only |
| **Navigation Pane outline** | **Clean hierarchy**; `Title` stays out of `H1-H3` | Often flat bold `Normal` runs | `Title` pollutes outline | PDF bookmarks only |
| **CSV data integrity** | **SHA-256 locked** inline & table CSV binding | LLM copies digits by hand | Manual copy-paste | External scripts |
| **Math & currency safety** | **Native Cambria OMML**; `$128/hr` & `0.004**` safe | Raw `$...$` or regex collisions | Compile-only | Native math, no `.docx` |
| **Delivery quality gate** | **15 OOXML checks** + JSON agent repair hints | Best-effort visual spot check | None | Compiler log only |

<details>
<summary><strong>Repository Layout &amp; Contributor Verification Suite</strong></summary>

- [`SKILL.md`](SKILL.md) and [`references/`](references/style-contracts.md): Compact `< 24 KB` agent skill specification, style contract reference, data-binding syntax, and Schematron rule catalog.
- [`memo_docx/`](memo_docx/cli.py): Core Python package implementing compilation, OOXML post-processing, lossless remediation, template extraction, QA rules, scaffolding, and isolated visual rendering.
- [`examples/`](examples/README.md) and [`demo-compendium/`](demo-compendium/en-ml-eval/memo.md): Four showcase suites (`01` through `04`) with committed `.docx` outputs plus bilingual regression monographs.
- [`scripts/`](scripts/build_readme_svgs.py) and [`tests/`](tests/test_qa.py): Deterministic SVG generator and `pytest` behavioral regression suite.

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
