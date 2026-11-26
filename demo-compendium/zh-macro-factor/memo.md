---
title: "合成宏观状态切换因子的因果对齐与仓位风控说明书"
subtitle: "Causal Alignment, Rolling Standardization, and Piecewise Regime Sizing on Public Synthetic Time-Series Data"
---

::: {.memo-meta}
公开合成示范文档 · 纯黑白学术研究体例（无任何私有实盘或商业数据） · 全表由已校验 CSV 动态注入
:::

::: {.abstract}
**摘要**：本文档作为 `memo-docx` 中文学术研究说明书与线下汇报体例的公开合成示范，展示高密度数学公式、Booktabs 出版级三线表、真样式层级、动态交叉引用与 GB/T 7714 参考文献在 Word（`.docx`）中的一体化工程编译效果 [@gbt7714; @iso29500zh]。在公开合成三状态宏观时间序列上，结合严格 Point-in-Time 对齐与状态切换降档规则，全样本合成夏普比率达到 {{csv:data/regime_metrics.csv:regime_id=ALL:sharpe_ratio:num3}}，最大回撤控制在 {{csv:data/regime_metrics.csv:regime_id=ALL:max_drawdown:pct1}}，其中外生左尾防御状态（R3）将平均仓位压缩至 {{csv:data/regime_metrics.csv:regime_id=R3:avg_exposure:pct1}} [@hamilton1989regime]。文中全部统计数字均为教学用合成模拟数据，由 SHA-256 冻结清单校验后于编译期自动注入。
:::

# 1. 研究边界与因果对齐算子

离线模型评审与研究交接文档通常要求以可编辑 Word（`.docx`）归档，以便团队直接添加批注与修订留痕。为杜绝前视泄露，设外部观测序列 $S$ 的原始时间戳为 $u$、发布滞后自然日为 $d \in \mathbb{Z}_{\ge 0}$，定义严格 Point-in-Time 对齐算子 $\mathcal{P}_d$ 如 @eq:pit 所示：

$$ \mathcal{P}_d(S)(t) = S_{u^*(t)}, \qquad u^*(t) = \max\left\{\, u \in \text{dom}(S) : u + d < t \,\right\} $$ {#eq:pit}

其中真不等式 $u + d < t$ 保证 $t$ 日收盘决策绝不使用当日盘后才发布的跨时区信息。

## 1.1 因果滚动缩尾标准化

对任意因果对齐后的原始特征序列 $X_t$，在过去 $W$ 个交易日有效集合 $I_t$ 上执行 $1\%$ 至 $99\%$ 缩尾标准化，定义如 @eq:zscore 所示：

$$ \mathcal{Z}_{W, m}^{\text{win}}(X_t) = \frac{\text{clip}\!\left(X_t,\ q_{0.01}(I_t),\ q_{0.99}(I_t)\right) - \mu(I_t)}{s(I_t)} $$ {#eq:zscore}

当有效样本数 $|I_t| < m$ 或样本标准差 $s(I_t) = 0$ 时，输出缺失标记并由下游风控层回退至保守仓位。

# 2. 分段状态仓位映射与合成回测表现

结合内外部景气超额信号 $e_t$ 与隐状态压力概率 $p_{\text{stress},t}$ [@hamilton1989regime]，仓位乘数 $m_t \in [0, 1]$ 按 @eq:sizing 执行分段映射：

$$ m_t = \begin{cases} 0.85, & e_t > 0 \ \land\ p_{\text{stress},t} \le 0.30 \\ 0.45, & |e_t| \le 0.50 \ \land\ p_{\text{stress},t} \le 0.60 \\ 0.15, & p_{\text{stress},t} > 0.60 \end{cases} $$ {#eq:sizing}

@tbl:regimes 汇总了公开合成三状态样本的年化收益、波动率、夏普比率、最大回撤与平均仓位暴露。单次离线模拟成本估算低于 $10 算力预算。

```csv-table
source: data/regime_metrics.csv
caption: "表 1：合成三状态宏观择时样本绩效与仓位暴露汇总（公开合成示范数据）"
label: regimes
note: "本表全部数值为合成示范数据，编译时直接读取 data/regime_metrics.csv 并经 SHA-256 清单核验，不代表任何实盘策略。"
columns: [regime_id, regime_name, sample_days, ann_return, ann_vol, sharpe_ratio, max_drawdown, avg_exposure]
headers: [状态代码, 宏观状态定义, 样本日数, 年化收益, 年化波动, 夏普比率, 最大回撤, 平均仓位]
formats:
  sample_days: int
  ann_return: pct1
  ann_vol: pct1
  sharpe_ratio: num3
  max_drawdown: pct1
  avg_exposure: pct1
```

如 @tbl:regimes 所示，在扩张共振期（R1）策略保持 {{csv:data/regime_metrics.csv:regime_id=R1:avg_exposure:pct1}} 仓位并录得 {{csv:data/regime_metrics.csv:regime_id=R1:sharpe_ratio:num3}} 的合成夏普；进入外生压力状态（R3）后，依据 @eq:sizing 降档机制，回撤显著收敛至 {{csv:data/regime_metrics.csv:regime_id=R3:max_drawdown:pct1}}。

# 参考文献
