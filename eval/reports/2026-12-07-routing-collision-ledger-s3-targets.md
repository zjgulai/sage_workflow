---
title: 路由碰撞台账：S2 批量扩容后登记的 4 例语义碰撞（S3 验收靶点）
doc_type: eval-report
lifecycle: implemented
class: eval
date: 2026-12-07
status: active
owner: sage-workflow
related: [ADR-0005, spec-31, ticket-34]
---

# 路由碰撞台账（S3 专家先验路由验收靶点）

## Problem

S2 批量物化将技能库从 81 扩容至 249（路由基准 408 → 1,313 用例）后，4 例原有用例从 hit@1 微幅退至 hit@2。4 例受害者均居第 2 位且分差微小（0.2–2.0），`hit@3=97.5%` 证明正确答案几乎总在候选前三。关键词补丁实验（向受害技能注入触发词）产生打地鼠效应（修 4 坏 5+），已回退；结论：碰撞属结构性语义歧义，需 S3 专家先验路由根治。

## 登记碰撞（重建基线前实测）

| # | 受害技能 | 窃取者 | 分差 | 碰撞性质 |
|---|---|---|---|---|
| 1 | seo-multilingual | mkt-ad-creative | 0.2 | 跨族噪声吸附（hreflang 用例） |
| 2 | seo-main-hub | seo-multilingual | 0.6 | 同族母子技能边界歧义（整体规划 vs 多语言专项） |
| 3 | kee-knowledge-similarity-analyzer | kee-mece-knowledge-extractor | 2.0 | 同族相邻工艺边界歧义（相似判重 vs MECE 萃取） |
| 4 | lute-llm-tech-research | lute-skills-manage | 0.6 | 生态情报 vs 技能管理边界歧义 |

## S3 验收判据

1. 实施专家先验路由（Expert-Scoped BM25）后，上述 4 例全部恢复 hit@1 且零新增回归。
2. 全量门禁 hit@1 从 0.9033 基线显著回升（目标 ≥0.94）。
3. 禁止以删除用例或放宽阈值换取绿灯。

## 基线重建记录

- 2026-12-07：经用户裁决，以 `eval/runs/20261207T082850Z-lexical.json`（n=1313, hit@1=0.9033）为扩容后新基线；门禁实测 `GATE PASS: hit@1 0.9033 >= 0.9033, 0 regressions`。

## S3 闭环记录

- 2026-12-07：Expert-Scoped BM25 已实施并通过验收；证据 run：`eval/runs/20261207T104713Z-lexical.json`。
- 验收读数：n=1,313；hit@1=95.89%；hit@3=99.16%；hit@5=99.70%；MRR=0.9753；avoid_leak=2.1%。
- 对照旧基线 `20261207T082850Z-lexical.json`：FIXED=73；REGRESS=0；未删除用例；阈值保持 0.94。
- 4 例登记碰撞全部恢复 hit@1：`seo-multilingual`、`seo-main-hub`、`kee-knowledge-similarity-analyzer`、`lute-llm-tech-research`。
- raw global 对照读数保留在同一 run 内：hit@1=90.48%；hit@3=97.49%；hit@5=98.78%；MRR=0.9393。该读数用于监控无专家上下文的全局检索退化。
