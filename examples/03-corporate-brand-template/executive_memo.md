---
title: "Q4 Cloud FinOps & Spot Capacity Allocation Memorandum"
subtitle: "Executive Infrastructure Review Using Extracted Corporate Brand Contract"
author: "Platform Economics Group"
date: "2026-11-28"
---

# 1. Blended Capacity Cost Model

By combining 1-year committed reservations ($w_c$) with checkpointed spot capacity ($w_s$),
blended unit compute cost $C_{\text{eff}}$ satisfies @eq:blended_cost while holding monthly
on-demand spillover below $35k ($420k annualized):

$$ C_{\text{eff}} = C_{\text{od}} \left(1 - w_c \delta_c - w_s \eta_s (1 - \pi_{\text{preempt}})\right) $$ {#eq:blended_cost}

## 1.1 Q4 Cluster Spend Breakdown

Table @tbl:finops summarizes monthly run-rate spend across production workloads, achieving
{{csv:finops_tiers.csv:cluster=Total-Q4-RunRate:savings_pct:pct1}} aggregate reduction.

```csv-table
source: finops_tiers.csv
id: tbl:finops
caption: Monthly cloud compute spend ($k USD) before and after spot-orchestration rollout.
columns:
  - col: cluster
    header: Workload Pool
  - col: on_demand_k
    header: On-Demand ($k)
    format: num1
  - col: committed_k
    header: Committed ($k)
    format: num1
  - col: effective_k
    header: Blended ($k)
    format: num1
  - col: savings_pct
    header: Net Savings
    format: pct1
```
