---
name: win-loss-dataset
description: Structure for capturing qualitative + quantitative win/loss insights with consistent tagging。触发词：win loss dataset。
version: 1.0.0
complexity: minimal
compatibility:
  claude:
    status: native
  kimi:
    status: native
  cursor:
    status: native
  gpt:
    status: bridge
  minimax:
    status: bridge
when_not_to_use:
- 超出本技能声明职责边界的无关通用闲聊或缺少必要输入上下文的请求
title: 赢单输单数据集
triggers:
- 赢单输单数据集
- research-selection
---

# Win/Loss Dataset Skill

## When to Use
- Running structured win/loss programs.
- Aligning qualitative interviews with CRM metrics.
- Sharing insights across product, sales, pricing, and marketing teams.

## Framework
1. **Data Model** – deal metadata (segment, region, product, stage), outcome, competitor, primary driver, secondary driver, confidence.
2. **Qualitative Tags** – categories for pricing, product gaps, implementation, support, brand, relationships.
3. **Quotes & Evidence** – key quotes, call clips, doc references with consent + access controls.
4. **Analytics Layer** – dashboards for driver frequency, trendlines, influence on win rate, revenue impact.
5. **Action Tracking** – link insights to backlog items, status, owner, and due date.

## Templates
- Interview note template with pre-defined tags + drop-downs.
- Dataset schema (CSV/Sheet/BI) with validated fields.
- Dashboard layout for driver trends + revenue impact.

## Tips
- Keep raw qualitative notes but publish sanitized, anonymized snippets for broader sharing.
- Standardize driver taxonomy every quarter to avoid drift.
- Pair with `run-win-loss-program` command for automatic dataset updates.

---

## 输入

- 业务目标描述与相关结构化数据上下文。


## 输出

- 结构化分析结果、边界说明与可执行行动建议。
