# Showcase Examples

Every directory in `examples/` contains both its input sources and pre-built `.docx` artifacts so you can open the outputs directly in Microsoft Word before running a single command.

## Regenerate All Examples

Run the deterministic builder from the repository root:

```bash
python examples/build_examples.py
```

Every output `.docx` runs through the 15-rule OOXML Schematron gate during generation.

## Included Scenarios

| Directory | Workflow | Key Artifacts | What to Inspect in Word |
| :--- | :--- | :--- | :--- |
| [01-ai-draft-rescue](01-ai-draft-rescue/) | `remediate` and `remediate --redline` | `messy_ai_draft.docx`, `clean.docx`, `redlined.docx` | Top banner promoted to centered `Title` without polluting the Navigation Pane; `1.` and `1.1` promoted to real headings; raw `**bold**`, `*italic*`, and `$...$` LaTeX converted to native Word formatting and Cambria Math OMML; `$128/hr ($USD)` rate and `0.004**` p-value stars left untouched; two inline Staff Reviewer comments and a prior tracked edit preserved losslessly. |
| [02-quant-research-briefing](02-quant-research-briefing/) | `compile --toc --verify-hashes` | `memo.md`, `data/walkforward_regimes.csv`, `figures/equity_drawdown.png`, `briefing.docx` | Zero-transcription SHA-256 CSV binding for inline numbers and Booktabs tables; 300-DPI two-panel cumulative wealth and drawdown figure with `REF` cross-references; right-numbered display equations; native Word `TOC` field; BibTeX bibliography. |
| [03-corporate-brand-template](03-corporate-brand-template/) | `extract-template` + branded `compile` | `corporate_exemplar.docx`, `extracted/navy_executive.json`, `branded_executive_memo.docx` | Non-monochrome corporate Deep Navy `#1B365D` heading palette and Georgia typography extracted from an exemplar `.docx` and applied to a compiled Cloud FinOps memorandum with exact Booktabs geometry and OMML equations. |

## CLI Commands Used

### 1. Rescue an Existing AI Word Draft with Tracked Changes

```bash
memo-docx remediate examples/01-ai-draft-rescue/messy_ai_draft.docx \
  -o examples/01-ai-draft-rescue/redlined.docx \
  --preset monograph \
  --redline
```

### 2. Compile a Data-Verified Research Briefing

```bash
memo-docx compile examples/02-quant-research-briefing/memo.md \
  -o examples/02-quant-research-briefing/briefing.docx \
  --preset monograph \
  --bibliography examples/02-quant-research-briefing/references.bib \
  --csl en-numeric \
  --toc \
  --verify-hashes examples/02-quant-research-briefing/hashes.json
```

### 3. Extract a Corporate Brand Contract and Compile Against It

```bash
memo-docx extract-template examples/03-corporate-brand-template/corporate_exemplar.docx \
  -o examples/03-corporate-brand-template/extracted \
  --name navy_executive

memo-docx compile examples/03-corporate-brand-template/executive_memo.md \
  -o examples/03-corporate-brand-template/branded_executive_memo.docx \
  --contract examples/03-corporate-brand-template/extracted/navy_executive.json \
  --reference-doc examples/03-corporate-brand-template/extracted/navy_executive.docx
```
