<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/ui/hero-zh-dark.svg">
  <source media="(prefers-color-scheme: light)" srcset="docs/ui/hero-zh-light.svg">
  <img alt="memo-docx 中文主视觉横幅" src="docs/ui/hero-zh-light.svg" width="100%">
</picture>

<p>
  <a href="https://github.com/Cyber-Marty/memo-docx/actions/workflows/visual-ci.yml"><img src="https://img.shields.io/github/actions/workflow/status/Cyber-Marty/memo-docx/visual-ci.yml?branch=main&style=flat-square&label=CI%20%26%20%E8%A7%86%E8%A7%89%E9%97%A8%E7%A6%81" alt="CI 与视觉门禁"></a>
  <img src="https://img.shields.io/badge/Python-3.10%2B-2563EB?style=flat-square&logo=python&logoColor=white" alt="Python 3.10+">
  <img src="https://img.shields.io/badge/Pandoc_3-%E5%86%85%E7%BD%AE%E5%BC%80%E7%AE%B1%E5%8D%B3%E7%94%A8-0D9488?style=flat-square" alt="Pandoc 3 内置">
  <img src="https://img.shields.io/badge/Agent_%E7%94%9F%E6%80%81-11%2B-7C3AED?style=flat-square" alt="11+ Agent 生态">
  <a href="LICENSE"><img src="https://img.shields.io/badge/License-MIT-1F6FEB?style=flat-square" alt="MIT 许可证"></a>
</p>

<p>
  <a href="#实测视觉证明">实测视觉证明</a> ·
  <a href="#全生态-agent-与-harness-支持">Agent 技能接入</a> ·
  <a href="#30-秒快速上手">快速上手</a> ·
  <a href="#核心架构一览">核心架构</a> ·
  <a href="#横向能力对比">横向对比</a> ·
  <a href="README.md"><strong>English</strong></a>
</p>

</div>

企业与机构的投研报告、算法与模型说明书、架构评审及合规公文依然流转在 **Microsoft Word 与 WPS Office** 中，因为业务负责人与风控团队依赖**行内批注**和**修订留痕**逐条拍板。`memo-docx` 既能原地解包修复大模型混排 `.docx` 草稿且不丢一条批注，也能将 SHA-256 锁定的 CSV 指标、原生可编辑 OMML 公式、国标三线表以及**中文宋体与西文 Times New Roman 自动分离**的学术排版一键编译为零告警成品文档。

```bash
uv tool install git+https://github.com/Cyber-Marty/memo-docx.git
memo-docx install-skill --target auto --global

# 零安装单行体验：直接把任意现有 Word 草稿转为可审阅修订红线（虚拟环境内 pipx / pip 同样支持）
uvx --from git+https://github.com/Cyber-Marty/memo-docx.git memo-docx remediate draft.docx --redline
```

## 实测视觉证明

以下四组卡片均由仓库 [`examples/`](examples/README.md) 中已提交的真实 `.docx` 成品在 300 DPI 下实测渲染。点击每张图下方的 `.docx` 链接即可一键下载并在本地 Word 或 WPS 中直接打开核验。

### 1. 不丢一条批注，原地拯救大模型混排 Word 草稿

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/before-after-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/images/before-after-light.png">
  <img src="docs/images/before-after-light.png" alt="大模型混排 Word 草稿原地无损重构前后对比" width="100%">
</picture>

**一键下载并在 Word 中核验**：重构前 [`messy_ai_draft.docx`](examples/01-ai-draft-rescue/messy_ai_draft.docx?raw=1) · 纯净成品 [`clean.docx`](examples/01-ai-draft-rescue/clean.docx?raw=1) · 修订红线版 [`redlined.docx`](examples/01-ai-draft-rescue/redlined.docx?raw=1)

```bash
memo-docx remediate examples/01-ai-draft-rescue/messy_ai_draft.docx -o clean.docx
```

### 2. 桌面版 Microsoft Word 实机打开修订红线与批注验证

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/word-redline-proof-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/images/word-redline-proof-light.png">
  <img src="docs/images/word-redline-proof-light.png" alt="桌面版 Microsoft Word 实机打开 redlined.docx 验证大纲窗格、公式红线与批注保留" width="100%">
</picture>

**一键下载并在 Word 审阅选项卡体验**：[`redlined.docx`](examples/01-ai-draft-rescue/redlined.docx?raw=1) 生成 106 处无 ID 冲突的原生 `w:ins`、`w:del` 与 `*PrChange` 修订记录，左侧导航大纲干净无标题污染，右侧两条评审人批注完整保留。

```bash
memo-docx remediate examples/01-ai-draft-rescue/messy_ai_draft.docx --redline -o redlined.docx
```

### 3. 企业母版外科手术式修补与中文 GB/T 7714 量化执行说明书

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/zh-and-surgical-proof-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/images/zh-and-surgical-proof-light.png">
  <img src="docs/images/zh-and-surgical-proof-light.png" alt="企业母版外科手术修补与中文 GB/T 7714 量化说明书实测" width="100%">
</picture>

**一键下载并在 Word / WPS 中打开**：
- **04 · 中文量化算法说明书**：编译成品 [`vwap_execution_spec.docx`](examples/04-zh-quant-execution-spec/vwap_execution_spec.docx?raw=1) · 中文风控周报外科手术红线 [`zh_messy_draft.docx`](examples/04-zh-quant-execution-spec/zh_messy_draft.docx?raw=1) -> [`zh_surgical_redline.docx`](examples/04-zh-quant-execution-spec/zh_surgical_redline.docx?raw=1)
- **03B · 企业彩色母版零漂移修补**：修补前 [`corporate_board_draft.docx`](examples/03-corporate-brand-template/corporate_board_draft.docx?raw=1) -> 修补后 [`surgical_board_redline.docx`](examples/03-corporate-brand-template/surgical_board_redline.docx?raw=1)

```bash
memo-docx remediate examples/04-zh-quant-execution-spec/zh_messy_draft.docx --surgical --redline -o zh_surgical_redline.docx
```

### 4. 滚动样本外回测投研简报与企业品牌色母版逆向抽取

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/showcase-gallery-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/images/showcase-gallery-light.png">
  <img src="docs/images/showcase-gallery-light.png" alt="滚动样本外回测投研简报与企业深蓝品牌契约抽取对比" width="100%">
</picture>

**一键下载并在 Word 中打开**：
- **02 · 滚动样本外回测投研简报**：源码 [`memo.md`](examples/02-quant-research-briefing/memo.md) + [`hashes.json`](examples/02-quant-research-briefing/hashes.json) -> 成品 [`briefing.docx`](examples/02-quant-research-briefing/briefing.docx?raw=1)
- **03 · 企业深蓝母版逆向复刻**：母版样张 [`corporate_exemplar.docx`](examples/03-corporate-brand-template/corporate_exemplar.docx?raw=1) -> 品牌成品 [`branded_executive_memo.docx`](examples/03-corporate-brand-template/branded_executive_memo.docx?raw=1)

```bash
memo-docx extract-template examples/03-corporate-brand-template/corporate_exemplar.docx -o brand_tpl --name navy_exec
```

## 全生态 Agent 与 Harness 支持

<div align="center">
<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/ui/agent-dock-zh-dark.svg">
  <source media="(prefers-color-scheme: light)" srcset="docs/ui/agent-dock-zh-light.svg">
  <img alt="支持的 AI 编程智能体与 Harness 矩阵" src="docs/ui/agent-dock-zh-light.svg" width="100%">
</picture>
</div>

不同于让大模型每轮手写临时 Python 或 XML 脚本碰运气的常规技能，`memo-docx` 为智能体提供确定性编译器与**自愈式 JSON 诊断闭环**：一旦文档未通过门禁，`--json` 会直接返回违规规则编号与精准修复动作 `hints`，让 Claude Code、Codex 或 Cursor 一轮自动收敛。

```bash
# 自动探测当前工程或用户主目录已配置的全部智能体并一键装入 < 24 KB 技能包
memo-docx install-skill --target auto --global

# 输出结构化 JSON 门禁诊断与确定性修复指引，供智能体闭环自愈
memo-docx qa draft.docx --strict --json
```

<details>
<summary><strong>查看全部 11 类命名 Agent / Harness 安装参数与路径对照表</strong></summary>

| Agent / Harness | CLI 目标参数 | 项目级技能目录 | 用户全局目录 (`--global`) |
| :--- | :--- | :--- | :--- |
| **自动探测全部已装工具** | `--target auto` | 自动写入当前目录已存在的各智能体目录 | 自动写入 `~` 下已存在的各智能体目录 |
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
| **通用 `.agents` 标准** | `--target agents` | `.agents/skills/memo-docx/` | `~/.agents/skills/memo-docx/` |

</details>

## 30 秒快速上手

`pypandoc-binary` 已内置开箱即用的 Pandoc 3.x，因此 `compile`、`remediate`、`qa`、`extract-template`、`hash`、`init` 与 `install-skill` **无需额外安装任何系统外部二进制依赖**，以下单行命令在 Windows PowerShell 与 macOS / Linux Bash 下均可直接运行。

### 第一步：5 秒修复手头任意现有 Word 草稿

```bash
# 完整学术规范化并生成 Word 原生可审阅修订红线
memo-docx remediate draft.docx --redline -o draft_redlined.docx

# 企业母版外科手术模式：保留原有页边距、彩色表头与字体，仅将残留 **粗体** 与 $...$ 公式转为红线
memo-docx remediate weekly_report.docx --surgical --redline -o weekly_redlined.docx
```

### 第二步：一键初始化并编译中文 GB/T 7714 报告

```bash
# 生成中文投研脚手架（内置 CSV 数据、300 DPI 图表、BibTeX 与 SHA-256 清单）
memo-docx init my-report --template zh-research

# 编译为中文宋体 + 西文 Times New Roman 分离、国标三线表与预填充目录的 .docx
memo-docx compile my-report/memo.md --bibliography my-report/references.bib --csl zh-gbt7714 --toc --verify-hashes my-report/hashes.json
```

### 第三步：企业母版抽取与 300 DPI 视觉像素对比

```bash
# 从现有企业 Word 样张自动抽取非黑白品牌契约与 reference.docx
memo-docx extract-template corporate_exemplar.docx -o brand_tpl --name corp
memo-docx compile memo.md --contract brand_tpl/corp.json --reference-doc brand_tpl/corp.docx

# 可选 300 DPI 页面渲染与前后并排像素对比（需本机安装 LibreOffice + Poppler，或 Windows 桌面版 Word）
memo-docx doctor
memo-docx diff-visual draft.docx draft_redlined.docx -o visual_diff/
```

## 核心架构一览

<div align="center">
<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/ui/bento-zh-dark.svg">
  <source media="(prefers-color-scheme: light)" srcset="docs/ui/bento-zh-light.svg">
  <img alt="memo-docx 核心架构能力网格" src="docs/ui/bento-zh-light.svg" width="100%">
</picture>
</div>

## 横向能力对比

| 核心能力维度 | `memo-docx` | 常规 Agent Docx 技能 | 原生 Pandoc | LaTeX / Typst |
| :--- | :--- | :--- | :--- | :--- |
| **既有批注、嵌入图片与脚注** | **100% 原地保留**，自动触发无损对比门禁 | 每轮手写临时脚本，极易损坏关联 | 重新生成覆盖原文档 | 无法直接融入 Word 协作流 |
| **Word 原生修订红线** | **一键接受或拒绝**，`--redline` 与 `--surgical` | 需大模型临场手拼复杂 XML | 不支持 | 仅能对比 PDF 文本差异 |
| **中西文双栈字体与大纲层级** | **宋体 + Times 自动分离**，`Title` 独立于大纲 | 常退化为全文等线或普通粗体伪标题 | `Title` 混入一级大纲 | 仅 PDF 书签层级 |
| **CSV 统计数字防幻觉** | **SHA-256 清单锁定**，正文与三线表直连 CSV | 大模型手抄数字，重跑后易残留旧值 | 手工复制粘贴 | 需自行编写外部预处理脚本 |
| **公式编辑与金额/星号安全** | **原生 Cambria OMML**，`$10M` 与 `0.002**` 零误伤 | 残留 `$...$` 纯文本或正则误伤金额 | 仅编译期可用 | 公式优秀但无法交付 `.docx` |
| **交付前质量门禁** | **15 项 OOXML 门禁** + 智能体 JSON 自愈提示 | 依赖人工肉眼抽检 | 无内置校验 | 仅编译器报错日志 |

<details>
<summary><strong>仓库目录结构与开发者回归测试套件</strong></summary>

- [`SKILL.md`](SKILL.md) 与 [`references/`](references/style-contracts.md)：低于 24 KB 的渐进式智能体技能规范、排版契约手册、数据绑定语法与 15 项门禁目录。
- [`memo_docx/`](memo_docx/cli.py)：核心 Python 引擎，涵盖数据编译、OOXML 后处理、无损原地重构、母版逆向抽取、静态门禁与隔离态视觉渲染。
- [`examples/`](examples/README.md) 与 [`demo-compendium/`](demo-compendium/zh-macro-factor/memo.md)：四套已提交 `.docx` 成品的实测样例工程（`01` 至 `04`）及中英双语基准报告。
- [`scripts/`](scripts/build_readme_svgs.py) 与 [`tests/`](tests/test_qa.py)：确定性 SVG 组件生成脚本与 `pytest` 行为级回归测试集。

```bash
git clone https://github.com/Cyber-Marty/memo-docx.git
cd memo-docx
uv sync --extra dev
uv run pytest
uv run python examples/build_examples.py
```

</details>

## 开源许可

本项目基于 [MIT License](LICENSE) 开源发布。
