---
title: Company Research Under Review
doc_type: workflow
module: company-research
topic: skill-under-review
status: draft
created: 2026-05-31
updated: 2026-05-31
owner: self
source: human+ai
---

# Company Research Under Review

`company-research` 是公司级调研与尽调候选 Skill。当前状态是 `under_review`，不视为正式发布。

## 独立边界

它服务“公司本身”的深度研究，不服务“产品/品类/Listing/SEO/价格”的运营研究。

核心差异：

- L1-L4 深度分级。
- source tier 与关键事实交叉验证。
- 字段级 confidence。
- 风险/负面查询强制纳入。
- 洞察必须从事实推导到影响。
- Notes 必须记录冲突、缺口和反向观点。

## 晋升条件

- 通过 `skill-doctor --check`。
- 通过 `validate-skill --strict`。
- 至少完成 3 个 RED cases 的人工试跑记录。
- 至少有 1 个真实公司研究任务输出。
- 明确没有被 `pp-competitor-intelligence`、`pp-product-research-matrix` 或 `cbec-market-viability-auditor` 覆盖。

## 试跑记录

| 日期 | 类型 | 输出 | 结果 |
|---|---|---|---|
| 2026-05-31 | L1 company profile | `examples/l1-nvidia-company-profile-trial-20260531.md` | 通过：T1 来源覆盖基础信息、财务、团队和风险；未越界到选品或通用竞品矩阵 |
