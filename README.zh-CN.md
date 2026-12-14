# memo-docx（中文说明）

[![Visual CI](https://github.com/Cyber-Marty/memo-docx/actions/workflows/visual-ci.yml/badge.svg)](https://github.com/Cyber-Marty/memo-docx/actions/workflows/visual-ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-black.svg)](LICENSE)

> [**English**](README.md) | **中文说明**

**面向技术汇报、量化研究说明书与 AI Agent 工作流的学术级 Word `.docx` 编译器、无损 OOXML 重构器与 15 项自动门禁工具链。**

AI 编程助手擅长生成 Markdown 与 LaTeX，但企业评审、投研备忘录、故障复盘与跨部门签审依然运行在 Microsoft Word 上，因为审阅者依赖行内批注与修订留痕。传统导出脚本往往生成没有大纲层级的加粗假标题、漏出原始 `**加粗**` 与 `$...$` 公式文本、贴出刺眼的蓝底网格表；而一旦用 `python-docx` 从头重建文档，审阅者原有的批注与修订历史就会彻底丢失。

`memo-docx` 同时提供 CLI、Python 库与跨平台 Agent Skill，解决 Word 交付的两类核心难题：

1. **既有 `.docx` 原地无损重构**：直接解包现有 `.docx`，识别文档主标题与分级大纲，把残留的 `**粗体**`、`*斜体*` 与 `$...$` LaTeX 转为原生 Word 样式与可编辑 Cambria Math OMML 公式，把杂乱表格规整为精确版心宽度的 Booktabs 三线表，完整保留批注、内嵌图片与历史修订，并支持通过 `--redline` 输出原生 Word 修订红线。
2. **数据绑定单源编译**：从 Markdown、LaTeX 公式、经 SHA-256 校验的 CSV 指标与表格、高清图表及 BibTeX 文献出发，编译出通过 15 项 Schematron 级 OOXML 合规门禁的 `.docx` 文档。

> 定位说明：内置预设面向技术说明书、量化投研汇报与内部评审文档，不宣称任何期刊官方投稿模板。

## 实测视觉证明

### 1. AI 草稿原地无损重构

![memo-docx 对分布式推理故障复盘草稿重构前后的 300 DPI 对比图](docs/images/before-after-en.png)

基于 [`examples/01-ai-draft-rescue/`](examples/01-ai-draft-rescue/messy_ai_draft.docx) 的 `memo-docx qa --json` 实测指标：

| OOXML 门禁维度 | 典型 AI 混排草稿 | `memo-docx remediate` 重构后 |
| :--- | :--- | :--- |
| 标题与导航结构 | 3 个 Arial 加粗 `Normal` 假标题，无导航层级 | 首段晋升为居中无底线 `Title`，章节晋升为真 `Heading 1/2` 大纲 |
| 残留 Markdown 标记 | 5 处未解析 `**bold**` 与 `*italic*` 文本 | 5 处原生 `<w:b/>` 与 `<w:i/>` 样式，`0.004**` 显著性星号原样保留 |
| 公式与货币识别 | 2 处裸 LaTeX 源码混排 `$128/hr ($USD)` 费率 | 2 处可编辑 Cambria Math OMML 公式，`$128/hr ($USD)` 零误伤 |
| 正文直接格式覆盖率 | `100.0%` 行内字体、字号与颜色硬编码 | `0.0%` 直接格式残留，统一由 `word/styles.xml` 驱动 |
| 三线表与版心对齐 | 蓝底白字竖线网格表，列宽漂移 | 标准 Booktabs 三线表，精确对齐 `9184 dxa` 版心宽度 |
| 审阅批注与历史修订 | 2 条工程师行内批注 + 1 处既有修订插入 | 100% 无损保留并通过 `--original` 逐项核验 |
| 15 项 Schematron 门禁 | 未通过 | **0 错误、0 警告全部通过** |

### 2. 桌面版 Microsoft Word 实开 `--redline` 修订留痕

![本机桌面版 Microsoft Word 打开 redlined.docx 展示干净导航窗格、公式修订红线与完整保留的批注](docs/images/word-redline-proof.png)

执行 `memo-docx remediate messy_ai_draft.docx --redline` 会生成 `106` 处无 ID 冲突的原生 OOXML 修订记录。合作者在桌面版 Microsoft Word 中直接打开 [`redlined.docx`](examples/01-ai-draft-rescue/redlined.docx)，即可在保留全部历史批注的前提下逐条审阅、接受或拒绝每一处排版、三线表与公式修改。

### 3. 数据核验投研简报编译与企业品牌色母版抽取

![量化推进回测简报双页预览与深海蓝企业母版抽取报告](docs/images/showcase-gallery.png)

## 直接下载打开三套实战 `.docx` 样例

[`examples/`](examples/README.md) 目录内置完整输入源码与预编译 `.docx` 成品，无需运行代码即可直接在 Word 中打开查验：

| 样例目录 | 工作流 | 可直接打开的 `.docx` | 核心看点 |
| :--- | :--- | :--- | :--- |
| [`01-ai-draft-rescue`](examples/01-ai-draft-rescue/) | `remediate` 与 `--redline` | [`messy_ai_draft.docx`](examples/01-ai-draft-rescue/messy_ai_draft.docx)、[`clean.docx`](examples/01-ai-draft-rescue/clean.docx)、[`redlined.docx`](examples/01-ai-draft-rescue/redlined.docx) | 原地修复粘贴自大模型的 `**粗体**` 与 `$...$` 公式，保留 2 条审阅批注与既有修订记录。 |
| [`02-quant-research-briefing`](examples/02-quant-research-briefing/) | `compile --toc --verify-hashes` | [`briefing.docx`](examples/02-quant-research-briefing/briefing.docx) | SHA-256 锁定的 CSV 行内指标与三线表绑定、300 DPI 双面板净值回撤图、右编号公式、原生 `REF`/`TOC` 域与参考文献。 |
| [`03-corporate-brand-template`](examples/03-corporate-brand-template/) | `extract-template` + 品牌色编译 | [`branded_executive_memo.docx`](examples/03-corporate-brand-template/branded_executive_memo.docx) | 从 [`corporate_exemplar.docx`](examples/03-corporate-brand-template/corporate_exemplar.docx) 自动抽取 `#1B365D` 深海蓝品牌色与 Georgia 字体契约并复用于新报告。 |

## 与传统方案对比

| 能力项 | 手写 `python-docx` 脚本 | 裸调 `pandoc` CLI | 纯提示词 Docx Skill | `memo-docx` |
| :--- | :--- | :--- | :--- | :--- |
| 保留既有批注、内嵌媒体与历史修订 | `Document()` 重建即丢失 | 全量覆盖输出文件 | 随模型输出波动 | 原地解包 OPC 归档并通过 `LOSSLESS_PRESERVATION` 门禁强校验 |
| 输出 Word 原生可审阅 Tracked Changes | 需手写复杂修订 XML | 不支持 | 易产生重复 ID 或非法节点顺序 | 内置 `--redline`，严格遵循 ECMA-376 节点顺序与自增 ID |
| 修复既有 `.docx` 内的 `$...$` 与 `**粗体**` | 不支持 | 需导出再重转，破坏原格式 | 容易误伤美元金额与显著性星号 | 跨 Run 扫描转换，自动保护 `$128/hr ($USD)` 与 `0.004**` |
| CSV 零手抄数据绑定与哈希防篡改 | 需自行拼字符串 | 需外部预处理脚本 | 大模型手抄易出现幻觉或四舍五入漂移 | 内置 `{{csv:...}}`、`csv-table` 与 `--verify-hashes` |
| 三线表版心精确对齐与企业品牌色保留 | 需逐单元格写边框循环 | 默认输出普通网格表 | 每次生成样式不一致 | `StyleContract` 预设配合 `extract-template` 与 `--no-monochrome` |
| 交付前自动质量门禁 | 无 | 无 | 靠人工肉眼抽查 | 15 项 Schematron XML 校验加隔离渲染页视觉巡检 |

## 30 秒快速上手

需要 Python 3.11 及以上版本。`pypandoc-binary` 已自动内置 Pandoc 3.x；可选的渲染页视觉巡检支持 LibreOffice 或 Windows Word COM 配合 Poppler `pdftoppm`。

```bash
git clone https://github.com/Cyber-Marty/memo-docx.git
cd memo-docx
pip install .
memo-docx doctor --json
```

### 一键安装为 Agent Skill

一条命令将 [`SKILL.md`](SKILL.md)、[`references/`](references/style-contracts.md) 与自举 CLI 脚本安装至 Claude Code、Codex、Antigravity / `.agents` 或 Hermes：

```bash
memo-docx install-skill --target claude           # 安装至当前项目 .claude/skills/memo-docx
memo-docx install-skill --target agents --global  # 安装至全局 ~/.agents/skills/memo-docx
```

`--target` 支持 `agents`、`claude`、`codex`、`hermes`，也可通过 `-o <目录>` 指定任意路径。

### 初始化并编译新汇报项目

```bash
memo-docx init my-briefing --template research
memo-docx compile my-briefing/memo.md \
  --bibliography my-briefing/references.bib \
  --csl zh-gbt7714 \
  --toc \
  --verify-hashes my-briefing/hashes.json
```

3 至 5 页高密度一页纸简报可切换 `--preset brief`。

### 无损修复既有 `.docx` 草稿

```bash
# 纯黑白学术规范重构 -> 默认输出 draft.remediated.docx
memo-docx remediate draft.docx

# 开启 Word 修订红线模式 -> 默认输出 draft.redline.docx
memo-docx remediate draft.docx --redline --author "审校助手"

# 最小侵入模式：仅修复粘贴自大模型的公式与粗体斜体，完全保留企业原样式、页边距、品牌色与表格
memo-docx remediate corporate_draft.docx --surgical --redline
```

### 抽取团队或企业 Word 母版

```bash
memo-docx extract-template exemplar.docx -o team_tpl --name brand
memo-docx compile memo.md \
  --contract team_tpl/brand.json \
  --reference-doc team_tpl/brand.docx
```

### 渲染页视觉巡检与前后对比图

```bash
memo-docx render briefing.docx -o visual_pages --dpi 150 --json
memo-docx diff-visual draft.docx draft.remediated.docx -o visual_diff --dpi 150 --json
```

## 本地全量验证

```bash
pip install -e ".[dev]"
ruff check memo_docx scripts examples demo-compendium tests
pytest
python examples/build_examples.py
python demo-compendium/run_demos.py --render
```

## 许可

[MIT](LICENSE)
