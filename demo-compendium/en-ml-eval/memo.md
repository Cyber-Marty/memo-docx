---
title: "Deterministic Verification Gates for Agentic Document Pipelines"
subtitle: "A Synthetic Technical Memorandum Comparing Prompt-Only Word Generation Against Contract-Driven OOXML Compilation"
---

::: {.memo-meta}
Synthetic Research Compendium · Version 1.0 · Office-Compatible Monochrome Monograph Preset · All Metrics Dynamically Bound from Verified CSV Inputs
:::

::: {.abstract}
**Abstract**: Engineering and research teams deliver offline technical briefings in Microsoft Word (`.docx`) because reviewers expect direct commenting and tracked changes, yet unconstrained language models routinely emit broken direct formatting, grid-bordered tables, and unparsed LaTeX strings. On this synthetic benchmark compendium, enforcing a typed style contract, TeX-to-OMML transpilation, Booktabs table normalization, and a 15-rule Schematron conformance gate raises style conformance from {{csv:data/calibration_summary.csv:metric=style_conformance:baseline:pct1}} to {{csv:data/calibration_summary.csv:metric=style_conformance:memo_docx:pct1}} while reducing body direct-formatting overrides from {{csv:data/calibration_summary.csv:metric=direct_rpr_ratio:baseline:pct1}} to {{csv:data/calibration_summary.csv:metric=direct_rpr_ratio:memo_docx:pct1}} [@iso29500; @macfarlane2024pandoc]. All figures and tables in this document are synthetic demonstration data compiled directly from SHA-256 verified CSV files with zero manual transcription.
:::

# 1. Problem Formulation

Offline technical reviews, architecture proposals, and research memos still converge on Microsoft Word (`.docx`) because collaborators inspect drafts with native comments and tracked changes. When an AI agent writes a `.docx` without structural guardrails, three failure modes dominate: fake bold `Normal` paragraphs that break the Navigation Pane and automatic table of contents, visually noisy grid tables that violate publication typography [@fear2020booktabs], and raw LaTeX text fragments left outside native Office Math Markup Language (`OMML`).

## 1.1 Conformance Objective

Let a candidate package $D$ be unpacked into its Open Packaging Conventions XML parts $\mathcal{P}(D)$, and let $\mathcal{R}(C) = \{r_1, \dots, r_K\}$ denote the conformance rules parameterized by a typed style contract $C$. We define the binary release gate $G(D; C)$ in @eq:gate as the strict conjunction across all error-level rules:

$$ G(D; C) = \prod_{k=1}^{K} \mathbb{I}\!\left[v_k\!\left(\mathcal{P}(D), C\right) = 0\right] $$ {#eq:gate}

where $v_k(\cdot) \in \mathbb{Z}_{\ge 0}$ counts rule violations for check $r_k$. Unlike subjective visual impressions, $G(D; C) = 1$ guarantees zero empty math slots, zero unparsed LaTeX runs, exact fixed-grid Booktabs table widths, and verified `<w:updateFields w:val="true"/>` settings.

## 1.2 Direct-Formatting Drift Metric

To detect style-hierarchy erosion where runs paint font sizes and colors inline instead of inheriting from `word/styles.xml`, we measure the body direct-override ratio $\rho_{\text{dir}}$ in @eq:drift:

$$ \rho_{\text{dir}}(D) = \frac{1}{|\mathcal{B}(D)|} \sum_{p \in \mathcal{B}(D)} \mathbb{I}\!\left[\text{hasDirectOverride}(p)\right], \qquad \rho_{\text{dir}}(D) \le \tau_{\max} $$ {#eq:drift}

where $\mathcal{B}(D)$ is the set of non-table body paragraphs and $\tau_{\max} = 0.25$ is the contract ceiling. In contrast, inline currency values such as $0.04 per run or $100 compute budgets must pass through untouched as plain text.

# 2. Pipeline Architecture and Lossless Remediation

The toolchain splits document engineering into two deterministic modes sharing one `StyleContract` schema and one `lxml` OOXML primitive library:

1. **Single-Source Compilation**: Resolves SHA-256 verified CSV tables and inline metrics, parses Markdown and LaTeX through Pandoc and `texmath` [@macfarlane2024pandoc], formats citations via Citation Style Language [@zellner2019csl], and applies Booktabs rules, native `SEQ`/`REF`/`TOC` fields, and OMML normalization.
2. **Lossless Round-Trip Remediation**: Unpacks an existing messy `.docx` archive, leaves `word/comments.xml`, `word/media/*`, and prior tracked changes untouched, promotes pseudo-headings onto `Heading1` through `Heading3`, converts stray LaTeX runs into editable OMML, and optionally wraps every edit in Word Tracked Changes (`--redline`).

For rendered layout verification across Linux CI and Windows workstations, we track the normalized per-page visual diff score $d_m$ in @eq:vdiff:

$$ d_m(I^{\text{before}}_m, I^{\text{after}}_m) = \frac{1}{255 \cdot W H} \sum_{x=1}^{W} \sum_{y=1}^{H} \left| I^{\text{before}}_m(x, y) - I^{\text{after}}_m(x, y) \right| $$ {#eq:vdiff}

# 3. Synthetic Ablation Results

@tbl:ablation summarizes synthetic pipeline pass rates across four architecture tiers, while @tbl:calibration isolates the direct-formatting and lossless retention gains between prompt-only generation and `memo-docx`.

```csv-table
source: data/ablation_metrics.csv
caption: "Table 1: Synthetic Pipeline Conformance and Cost Comparison"
label: ablation
note: "Synthetic demonstration metrics loaded dynamically from data/ablation_metrics.csv. Costs are expressed in USD per build run."
columns: [pipeline, style_pass_rate, omml_pass_rate, booktabs_pass_rate, median_latency_s, cost_usd]
headers: [Pipeline Tier, Style Pass, OMML Pass, Booktabs Pass, Latency (s), Cost ($)]
formats:
  style_pass_rate: pct1
  omml_pass_rate: pct1
  booktabs_pass_rate: pct1
  median_latency_s: num1
  cost_usd: num2
```

```csv-table
source: data/calibration_summary.csv
caption: "Table 2: Baseline Versus memo-docx Structural Conformance Delta"
label: calibration
note: "All metrics are synthetic demonstration values verifying zero-transcription CSV binding."
columns: [metric, baseline, memo_docx, delta]
headers: [Conformance Dimension, Baseline, memo-docx, Delta]
formats:
  baseline: pct1
  memo_docx: pct1
  delta: signed_pct2
```

As reported in @tbl:ablation and @tbl:calibration, Booktabs compliance moves from {{csv:data/calibration_summary.csv:metric=booktabs_compliance:baseline:pct1}} to {{csv:data/calibration_summary.csv:metric=booktabs_compliance:memo_docx:pct1}}, and lossless comment retention improves by {{csv:data/calibration_summary.csv:metric=lossless_comment_retention:delta:signed_pct2}} at an estimated $0.04 per compilation.

# 4. Operational Boundaries

This tool is built for offline research briefings, model specifications, and internal technical memos. It does not claim publisher-approved journal submission templates, and final print pagination should be checked in Microsoft Word whenever cross-platform font substitution occurs in headless LibreOffice CI.

# References
