# memo-docx（中文说明）

[![Visual CI](https://github.com/Cyber-Marty/memo-docx/actions/workflows/visual-ci.yml/badge.svg)](https://github.com/Cyber-Marty/memo-docx/actions/workflows/visual-ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-black.svg)](LICENSE)

> [**English**](README.md) | **中文说明**

**面向研究说明书、线下汇报与技术资料整理的学术级 Word（`.docx`）编译器、无损 OOXML 重构器与视觉回归工具链。**

线下模型评审、研究汇报与技术交接依然高度依赖 Microsoft Word，因为审阅者需要原生批注与修订留痕。`memo-docx` 把 LaTeX 排印纪律、15 项 OOXML 静态校验与渲染页视觉巡检引入 `.docx` 工作流，让团队不离开 Word 也能产出干净、稳定、可继续编辑的学术级文档。

> 定位说明。本工具面向线下汇报、内部研究说明书与个人资料整理，不宣称任何期刊官方投稿合规模板。下方演示图全部基于 [`demo-compendium/`](demo-compendium/en-ml-eval/memo.md) 中的公开合成数据生成。

## 实测效果对比

### 原地无损重构（`remediate`）

![memo-docx 重构前后的渲染页对比图](docs/images/before-after-en.png)

英文合成示范包 `en-ml-eval` 经 `memo-docx qa --json` 实测数据对比（`ugly_baseline.docx` vs `remediated.docx`）：

| OOXML 合规门禁指标 | 典型 AI 丑稿（`ugly_baseline.docx`） | `memo-docx remediate` 重构后 |
| :--- | :--- | :--- |
| 真标题大纲（`w:outlineLvl`） | `0`（3 个加粗大字号 `Normal` 假标题） | **`3`**（原生 `Heading 1/2` 导航层级） |
| 原生 OMML 公式（`m:oMath`） | `0`（3 处未解析原始 LaTeX 文本） | **`2`**（行内与行间可编辑公式，`$0.04` 原样保留） |
| 正文直接格式覆盖率 | `100.0%`（`6/6` 正文段落） | **`0.0%`**（纯样式驱动排版） |
| 三线表规范与表宽（`BOOKTABS_*`） | `8` 项边框/表头违规，表宽漂移 `544 dxa` | **`0` 错误**，精确对齐 `9184 dxa` 版心宽度 |
| 纯黑白底纹校验（`document.xml`） | `26` 个 `<w:shd>` 彩色底纹 | **`0`**（纯黑 `#000000` 排印） |
| 原批注完整性（`word/comments.xml`） | `1` 条批注（`LeadReviewer`） | **`1` 条完整保留**（经 `--original` 逐项校验） |
| 15 项 QA 门禁总错误数 | **`9` 项错误（`passed: false`）** | **`0` 项错误（`passed: true`）** |

### Microsoft Word 桌面端实开 `--redline` 修订模式

![本机 Microsoft Word 打开 remediated_redline.docx 的实拍图，展示导航窗格、修订红线与右侧完整保留的原批注](docs/images/word-redline-proof.png)

附加 `--redline` 后，重构改动会封装为 Word 原生 Tracked Changes（`w:ins`、`w:del`、`w:pPrChange`、`w:rPrChange`）。上图为本机桌面版 Microsoft Word 实开 `remediated_redline.docx` 的完整视图，包含左侧真标题导航窗格、65 处可逐条接受或拒绝的红线修订（原始 LaTeX 删除线直接衔接原生 OMML 公式）、未误伤的 `$0.04` 货币文本、五列纯黑白三线表，以及右侧完整保留的 `LeadReviewer` 原批注。

## 核心能力

- **Mode 1 单源编译（`compile`）**。从 Markdown、LaTeX 公式、经 SHA-256 核验的 CSV 数据表与行内指标、以及 BibTeX 文献出发，经 Pandoc 3、`texmath`、自定义 Lua Filter 与轻量 CSL（`en-numeric`、`en-author-date`、`zh-gbt7714`）编译出带真样式层级、Booktabs 三线表、原生可编辑 OMML 公式及动态 `SEQ`/`REF`/`TOC` 域代码的 `.docx`。
- **Mode 2 无损原地重构（`remediate`）**。直接解包既有杂乱 `.docx`，把加粗大字号 `Normal` 假标题升级为真 `Heading 1/2/3`（含大纲级别），将正文中未解析的 `$...$` / `$$...$$` LaTeX 转为原生 OMML（严格放过 `$0.04`、`$100` 等货币写法），把蓝底竖线网格表洗为精确版心宽度的 Booktabs 三线表，并完整保留 `word/comments.xml`、内嵌图片与原有修订记录。开启 `--redline` 可把改动包装为 Word 原生 Track Changes。
- **2 套纯黑白预设 + 用户母版抽取（`extract-template`）**。内置 `monograph`（10.5 pt A4 完整研究说明书）与 `brief`（8.8 pt 高密度 3 到 5 页线下汇报版），并提供母版抽取命令从任意现有 `.docx` 自动生成 `StyleContract` JSON 与空正文 `reference.docx`。
- **15 项 Schematron 级 OOXML 合规门禁（`qa`）**。拦截空 OMML 槽位、裸反斜杠、残留 Markdown 符号、缺失 `w:outlineLvl`、直接格式泛滥、非三线表边框、表宽漂移、缺失 `<w:updateFields w:val="true"/>` 以及重构丢批注或媒体等问题。
- **隔离视觉渲染与前后对比（`render`、`diff-visual`）**。跨平台通过独立 `-env:UserInstallation` 临时配置调用 LibreOffice（Windows 下优先调用 `soffice.com`，规避无头崩溃 `0xe06d7363`），Windows 本地另支持独立进程 Word COM（`DispatchEx`），自动检测空白页与页边距溢出并生成并排 Before/After 对比图。

## 安装与环境自检

需要 Python 3.11+。`pypandoc-binary` 已自带 Pandoc 3.x；视觉渲染需要本机安装 LibreOffice 与 Poppler（`pdftoppm`），或使用仓库内的 Docker 镜像。

```bash
git clone https://github.com/Cyber-Marty/memo-docx.git
cd memo-docx
python -m venv .venv
# 激活 .venv
pip install -e ".[dev]"
memo-docx doctor --json
```

### 作为 Agent Skill 安装

仓库根目录的 [`SKILL.md`](SKILL.md) 遵循 Agent Skills 渐进式披露规范。直接将仓库目录复制或链接到所用 Agent 的 skill 目录（如 `.claude/skills/memo-docx/`、`.agents/skills/memo-docx/` 或 `~/.hermes/skills/memo-docx/`）即可触发。

## 快速上手

### 编译中文合成宏观因子说明书（GB/T 7714 + CSV 绑定 + 目录）

```bash
memo-docx compile demo-compendium/zh-macro-factor/memo.md \
  -o out/zh_monograph.docx \
  --preset monograph \
  --bibliography demo-compendium/zh-macro-factor/references.bib \
  --csl zh-gbt7714 \
  --header-title "合成宏观状态切换因子的因果对齐与仓位风控说明书" \
  --toc \
  --verify-hashes demo-compendium/zh-macro-factor/hashes.json \
  --json
```

### 无损重构既有丑 `.docx`（支持 `--redline` 修订留痕）

```bash
memo-docx remediate ugly.docx -o clean.docx --preset monograph --json
memo-docx remediate ugly.docx -o redlined.docx --preset monograph --redline --author "审校人" --json
```

### 一键复现中英双语示范包并生成前后视觉对比图

```bash
python demo-compendium/run_demos.py --render --out-dir demo-compendium/out
```

该命令使用公开合成数据跑通英文（[en-ml-eval](demo-compendium/en-ml-eval/memo.md)）与中文（[zh-macro-factor](demo-compendium/zh-macro-factor/memo.md)）两套示范文档的 `monograph`、`brief`、`remediate`、`--redline`、`extract-template`、严格 QA 校验及逐页 Before/After 视觉对比图。

## 本地全量验证

```bash
ruff check memo_docx scripts demo-compendium tests
pytest
```

## 许可

[MIT](LICENSE)
