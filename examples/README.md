# `memo-docx` Live Showcase Examples

All `.docx` artifacts in these four directories are generated deterministically by [`build_examples.py`](build_examples.py) and verified against the strict 15-rule Schematron QA suite with zero errors and zero warnings.

## 1. [`01-ai-draft-rescue/`](01-ai-draft-rescue/messy_ai_draft.docx)

Demonstrates **in-place lossless `.docx` remediation** on a messy LLM-exported SRE postmortem containing raw `**bold**`, raw inline/block LaTeX equations, fake Arial headings, bright blue grid borders, currency tokens (`$128/hr ($3,072/day)`), statistical significance stars (`0.004**`), two Staff SRE reviewer comments, and a prior tracked insertion.

- [`messy_ai_draft.docx`](01-ai-draft-rescue/messy_ai_draft.docx): Unremediated input `.docx`.
- [`clean.docx`](01-ai-draft-rescue/clean.docx): Clean monograph output preserving all reviewer comments and prior revisions.
- [`redlined.docx`](01-ai-draft-rescue/redlined.docx): Native Word Tracked Changes output (`--redline`) emitting 106 reviewable edits.

```bash
memo-docx remediate examples/01-ai-draft-rescue/messy_ai_draft.docx -o clean.docx
memo-docx remediate examples/01-ai-draft-rescue/messy_ai_draft.docx --redline -o redlined.docx
```

## 2. [`02-quant-research-briefing/`](02-quant-research-briefing/memo.md)

Demonstrates **zero-transcription compilation** from Markdown + SHA-256 locked CSV metrics + BibTeX citations + a 300-DPI dual-panel walk-forward chart into [`briefing.docx`](02-quant-research-briefing/briefing.docx).

```bash
memo-docx compile examples/02-quant-research-briefing/memo.md --bibliography examples/02-quant-research-briefing/references.bib --csl en-numeric --toc --verify-hashes examples/02-quant-research-briefing/hashes.json -o briefing.docx
```

## 3. [`03-corporate-brand-template/`](03-corporate-brand-template/executive_memo.md)

Demonstrates **corporate brand contract extraction** (`monochrome: false`, Deep Navy `#1B365D` + Georgia) and **zero-drift surgical corporate redlining** (`--surgical --redline`):

- [`corporate_exemplar.docx`](03-corporate-brand-template/corporate_exemplar.docx) -> [`branded_executive_memo.docx`](03-corporate-brand-template/branded_executive_memo.docx)
- [`corporate_board_draft.docx`](03-corporate-brand-template/corporate_board_draft.docx) -> [`surgical_board_redline.docx`](03-corporate-brand-template/surgical_board_redline.docx)

```bash
memo-docx extract-template examples/03-corporate-brand-template/corporate_exemplar.docx -o extracted --name navy_executive
memo-docx remediate examples/03-corporate-brand-template/corporate_board_draft.docx --surgical --redline -o surgical_board_redline.docx
```

## 4. [`04-zh-quant-execution-spec/`](04-zh-quant-execution-spec/memo.md)

Demonstrates **Chinese GB/T 7714-2015 academic compilation** and **Chinese surgical redlining**:

- [`memo.md`](04-zh-quant-execution-spec/memo.md) -> [`vwap_execution_spec.docx`](04-zh-quant-execution-spec/vwap_execution_spec.docx): SimSun + Times New Roman dual-script font separation, upright Chinese subtitle, `摘要：` above `目录`, localized `式 (1)` / `图 1` / `表 1`, mixed Chinese + English bibliography, and 300-DPI bilingual microstructure chart.
- [`zh_messy_draft.docx`](04-zh-quant-execution-spec/zh_messy_draft.docx) -> [`zh_surgical_redline.docx`](04-zh-quant-execution-spec/zh_surgical_redline.docx): Surgical Chinese risk-committee weekly report preserving Navy headers, `0.002**` stars, `$10M` / `$3,660` currency tokens, and Risk Director comments.

```bash
memo-docx compile examples/04-zh-quant-execution-spec/memo.md --bibliography examples/04-zh-quant-execution-spec/references.bib --csl zh-gbt7714 --toc --verify-hashes examples/04-zh-quant-execution-spec/hashes.json -o vwap_execution_spec.docx
memo-docx remediate examples/04-zh-quant-execution-spec/zh_messy_draft.docx --surgical --redline -o zh_surgical_redline.docx
```
