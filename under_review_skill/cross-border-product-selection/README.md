---
title: Cross Border Product Selection Under Review
doc_type: workflow
module: cross-border-product-selection
topic: skill-under-review
status: draft
created: 2026-05-31
updated: 2026-05-31
owner: self
source: human+ai
---

# Cross Border Product Selection Under Review

`cross-border-product-selection` 是 SKU 级跨境选品采集与校验候选 Skill。当前状态是 `under_review`，不视为正式发布。

## 独立边界

它的独立价值不是“做选品分析”，而是保证选品分析前的数据采集足够细：

- listing page 只用于发现 ASIN。
- detail page 才是最终数据源。
- variant 必须展开为 SKU 级记录。
- 图片 URL 需要真实提取与可访问验证。
- 缺字段或校验失败时停止，不用 mock 或推断补齐。

## 晋升条件

- 通过 `skill-doctor --check`。
- 通过 `validate-skill --strict`。
- 完成 `tests/red-cases.md` 的人工试跑记录。
- 至少用一个真实公开页面或用户授权样本完成 JSON/CSV 输出。
- 证明其不能被 `data-web-scrapy-designer` 或 `da-amazon-sorftime-research` 完全替代。

## 试跑记录

| 日期 | 类型 | 输出 | 结果 |
|---|---|---|---|
| 2026-05-31 | Public detail page SKU expansion | `examples/allbirds-tree-runner-detail-page-trial-20260531.md` | 通过：7 个尺码变体展开为 7 行；图片 URL 来自页面结构化数据并 HEAD 200；同时修正 schema 支持非 Amazon `product_id` |
