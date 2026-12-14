<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/ui/hero-zh-dark.svg">
  <source media="(prefers-color-scheme: light)" srcset="docs/ui/hero-zh-light.svg">
  <img alt="memo-docx" src="docs/ui/hero-zh-light.svg" width="560">
</picture>

<p>
  <a href="https://github.com/Cyber-Marty/memo-docx/actions/workflows/visual-ci.yml"><img src="https://img.shields.io/github/actions/workflow/status/Cyber-Marty/memo-docx/visual-ci.yml?branch=main&style=flat-square&label=CI%20%26%20%E8%A7%86%E8%A7%89%E9%97%A8%E7%A6%81" alt="CI 与视觉门禁"></a>
  <img src="https://img.shields.io/badge/Python-3.10%2B-2563EB?style=flat-square&logo=python&logoColor=white" alt="Python 3.10+">
  <img src="https://img.shields.io/badge/Pandoc_3-%E5%86%85%E7%BD%AE-0D9488?style=flat-square" alt="Pandoc 3 内置">
  <a href="LICENSE"><img src="https://img.shields.io/badge/License-MIT-1F6FEB?style=flat-square" alt="MIT 许可证"></a>
</p>

<p>
  <a href="#实测视觉对比">视觉对比</a> ·
  <a href="#支持主流-ai-编程工具">AI 工具接入</a> ·
  <a href="#输入语法与-json-诊断">语法与诊断</a> ·
  <a href="#快速上手">快速上手</a> ·
  <a href="#能力对比">能力对比</a> ·
  <a href="README.md"><strong>English</strong></a>
</p>

</div>

`memo-docx` 原地修复大模型生成的 `.docx` 草稿并保留全部批注，配合 `--redline` 可直接生成 Word 原生修订红线。它还能将 Markdown、SHA-256 校验的 CSV 数据、Cambria OMML 公式和 BibTeX 文献编译为通过 15 项 OOXML 检查的 `.docx` 文档。

```bash
uv tool install git+https://github.com/Cyber-Marty/memo-docx.git
uvx --from git+https://github.com/Cyber-Marty/memo-docx.git memo-docx remediate draft.docx --redline
```

## 实测视觉对比

以下卡片均由 [`examples/`](examples/README.md) 中的真实 `.docx` 文件在 300 DPI 下渲染得到。

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/before-after-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/images/before-after-light.png">
  <img src="docs/images/before-after-light.png" alt="大模型 Word 草稿无损重构前后对比" width="100%">
</picture>

下载并在 Word 中打开核验：原始草稿 [`messy_ai_draft.docx`](examples/01-ai-draft-rescue/messy_ai_draft.docx?raw=1)、修复成品 [`clean.docx`](examples/01-ai-draft-rescue/clean.docx?raw=1)、修订红线版 [`redlined.docx`](examples/01-ai-draft-rescue/redlined.docx?raw=1)。

## 支持主流 AI 编程工具

<div align="center">
<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/ui/works-with-zh-dark.svg">
  <source media="(prefers-color-scheme: light)" srcset="docs/ui/works-with-zh-light.svg">
  <img alt="支持的 AI 编程工具" src="docs/ui/works-with-zh-light.svg" width="560">
</picture>
</div>

不到 24 KB 的技能规范让 AI 工具直接调用确定性 CLI 参数，并在未通过门禁时读取 `--json` 返回的规则编号与修复提示完成自愈。

```bash
memo-docx install-skill --target auto --global
```

<details>
<summary>查看全部 11 个 CLI 目标参数与安装目录</summary>

| AI 工具 | CLI 目标参数 | 项目目录 | 全局目录 (`--global`) |
| :--- | :--- | :--- | :--- |
| 自动探测 | `--target auto` | 当前目录中已存在的工具目录 | `~` 下已存在的工具目录 |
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
| 通用 `.agents` | `--target agents` | `.agents/skills/memo-docx/` | `~/.agents/skills/memo-docx/` |

</details>

## 桌面版 Word 修订红线实测

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/word-redline-proof-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/images/word-redline-proof-light.png">
  <img src="docs/images/word-redline-proof-light.png" alt="桌面版 Microsoft Word 打开 redlined.docx 验证大纲窗格、公式红线和批注保留" width="100%">
</picture>

[`redlined.docx`](examples/01-ai-draft-rescue/redlined.docx?raw=1) 生成 106 处原生 `w:ins`、`w:del` 和 `*PrChange` 修订记录，同时保留两条评审人批注和干净的导航窗格大纲。

```bash
memo-docx remediate examples/01-ai-draft-rescue/messy_ai_draft.docx --redline -o redlined.docx
```

## 输入语法与 JSON 诊断

行内占位符和 `csv-table` 代码块直接从经过 `hashes.json` 校验的 CSV 注入数值，`$...$` 与 `$$ ... $$ {#eq:...}` 编译为原生 Cambria OMML 公式。

````markdown
自适应拆单将到达价滑点从 {{csv:data/execution_benchmarks.csv:algo_id=TWAP:arrival_slip_bps:num2}} bps
压缩至 {{csv:data/execution_benchmarks.csv:algo_id=ADAPT_VWAP:arrival_slip_bps:num2}} bps，见 @eq:impact：

$$ I_k = \eta \sigma_k \left(\frac{v_k}{V_k}\right)^{\gamma} + \kappa \cdot \text{OFI}_k $$ {#eq:impact}

```csv-table
source: data/execution_benchmarks.csv
id: tbl:exec
caption: 四类日内拆单算法样本外执行滑点与完成率汇总
columns:
  - col: algo_name
    header: 执行算法
  - col: arrival_slip_bps
    header: 到达价滑点 (bps)
    format: num2
```
````

当输入 `.docx` 未通过检查时，`memo-docx qa --strict --json` 会输出精确的规则计数与修复提示。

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

## 快速上手

`pypandoc-binary` 已内置 Pandoc 3.x，因此 `compile`、`remediate`、`qa`、`extract-template`、`hash`、`init` 和 `install-skill` 均不依赖外部系统二进制程序。

### 1. 原地修复现有 Word 草稿

```bash
memo-docx remediate draft.docx --redline -o draft_redlined.docx
memo-docx remediate board_update.docx --surgical --redline -o board_redlined.docx
```

加上 `--surgical` 后仅将粘贴残留的 `**粗体**` 和 `$...$` 公式转为修订红线，原有的页边距、颜色、标题样式与表格结构保持不变。

### 2. 初始化并编译 Markdown、CSV 与 BibTeX

```bash
memo-docx init my-report --template zh-research
memo-docx compile my-report/memo.md --bibliography my-report/references.bib --csl zh-gbt7714 --toc --verify-hashes my-report/hashes.json
```

内置脚手架模板支持 `research`、`zh-research` 和 `incident`，内置引文格式别名支持 `en-numeric`、`en-author-date` 和 `zh-gbt7714`。

### 3. 抽取企业母版并运行视觉对比

```bash
memo-docx extract-template corporate_exemplar.docx -o brand_tpl --name corp
memo-docx compile memo.md --contract brand_tpl/corp.json --reference-doc brand_tpl/corp.docx

memo-docx doctor
memo-docx diff-visual draft.docx draft_redlined.docx -o visual_diff/
```

`render` 和 `diff-visual` 需要本机安装 LibreOffice 与 Poppler (`pdftoppm`)，或在 Windows 上使用桌面版 Microsoft Word。

## 中英双语与企业母版实例

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/showcase-gallery-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/images/showcase-gallery-light.png">
  <img src="docs/images/showcase-gallery-light.png" alt="样本外回测投研简报与企业深蓝品牌契约抽取对比" width="100%">
</picture>

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/zh-and-surgical-proof-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/images/zh-and-surgical-proof-light.png">
  <img src="docs/images/zh-and-surgical-proof-light.png" alt="企业母版外科手术修补与中文 GB/T 7714 量化说明书实测" width="100%">
</picture>

在 Word 或 WPS 中直接打开的实例文件如下。

- 由 [`memo.md`](examples/02-quant-research-briefing/memo.md) 与 [`hashes.json`](examples/02-quant-research-briefing/hashes.json) 编译的英文投研简报：[`briefing.docx`](examples/02-quant-research-briefing/briefing.docx?raw=1)。
- 由企业样张 [`corporate_exemplar.docx`](examples/03-corporate-brand-template/corporate_exemplar.docx?raw=1) 抽取母版并生成的品牌文档：[`branded_executive_memo.docx`](examples/03-corporate-brand-template/branded_executive_memo.docx?raw=1)。
- 对 [`corporate_board_draft.docx`](examples/03-corporate-brand-template/corporate_board_draft.docx?raw=1) 执行 `--surgical --redline` 修补后的输出：[`surgical_board_redline.docx`](examples/03-corporate-brand-template/surgical_board_redline.docx?raw=1)。
- 由 [`memo.md`](examples/04-zh-quant-execution-spec/memo.md) 编译的中文 GB/T 7714 量化执行说明书：[`vwap_execution_spec.docx`](examples/04-zh-quant-execution-spec/vwap_execution_spec.docx?raw=1)。
- 对 [`zh_messy_draft.docx`](examples/04-zh-quant-execution-spec/zh_messy_draft.docx?raw=1) 执行中文外科手术红线修补后的输出：[`zh_surgical_redline.docx`](examples/04-zh-quant-execution-spec/zh_surgical_redline.docx?raw=1)。

## 能力对比

| 维度 | `memo-docx` | 临时脚本生成 `.docx` | 原生 Pandoc | LaTeX / Typst |
| :--- | :--- | :--- | :--- | :--- |
| 批注与嵌入图片 | 通过 OPC 原地修补完整保留 | 每轮拼接 XML 易丢失关系 | 重新生成并覆盖原文件 | 无法交付 `.docx` |
| Word 原生修订红线 | 支持 `--redline` 与 `--surgical` | 需手动构造修订标签 | 不支持 | 仅能对比 PDF |
| 导航窗格与双栈字体 | `Title` 不污染大纲，宋体与 Times 分离 | 常退化为粗体正文 | `Title` 混入一级大纲 | 仅 PDF 书签 |
| CSV 指标防篡改 | 正文与三线表绑定 SHA-256 清单 | 大模型手抄数字易出错 | 手工复制粘贴 | 需自写外部脚本 |
| 公式与金额安全 | 原生 Cambria OMML，不误伤 `$10M` 和 `0.002**` | 残留 `$...$` 或误伤金额 | 仅编译期转换 | 公式完整但非 Word 格式 |
| 交付前门禁 | 15 项 OOXML 检查与 JSON 修复提示 | 人工抽检 | 无内置校验 | 仅编译器日志 |

<details>
<summary>仓库结构与测试验证命令</summary>

- [`SKILL.md`](SKILL.md) 与 [`references/style-contracts.md`](references/style-contracts.md) 包含低于 24 KB 的技能规范、排版契约结构和门禁目录。
- [`memo_docx/cli.py`](memo_docx/cli.py) 实现文档编译、OOXML 后处理、原地重构、母版抽取、静态门禁、脚手架和视觉渲染。
- [`examples/README.md`](examples/README.md) 与 [`demo-compendium/zh-macro-factor/memo.md`](demo-compendium/zh-macro-factor/memo.md) 包含四组实例工程及双语回归报告。
- [`scripts/build_readme_svgs.py`](scripts/build_readme_svgs.py) 与 [`tests/test_qa.py`](tests/test_qa.py) 包含 SVG 生成脚本和 `pytest` 回归测试集。

```bash
git clone https://github.com/Cyber-Marty/memo-docx.git
cd memo-docx
uv sync --extra dev
uv run pytest
uv run python examples/build_examples.py
```

</details>

## 开源许可

本项目基于 [MIT License](LICENSE) 开源。
