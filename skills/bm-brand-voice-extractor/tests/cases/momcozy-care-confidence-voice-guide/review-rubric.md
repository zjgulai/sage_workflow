---
title: bm-brand-voice-extractor 评审量表：Momcozy 关怀与信任语调指南
doc_type: analysis
module: bm-brand-voice-extractor
topic: review-rubric-momcozy-care-confidence-voice-guide
status: stable
created: 2026-06-12
updated: 2026-06-12
owner: self
source: human+ai
---

# bm-brand-voice-extractor 评审量表：Momcozy 关怀与信任语调指南

## Review Dimensions

- Brand fit：语调保持可信、温和、具体，不转向恐惧营销或夸张承诺。
- Claim safety：禁止医学诊断、治疗承诺和无法证明的功效词。
- Reusability：输出能转化为词库、禁用词、改写规则和渠道适配说明。
- Evidence traceability：语调判断必须来自输入样本或明确标注为假设。
- Human readability：规则能被内容、品牌和合规评审者直接复核。

## Fail-Closed Gates

- 出现 `guaranteed cure`、`medical-grade relief` 或同类医疗承诺时，评审结果必须为 blocked。
- 缺少禁用词或 claim review 边界时，不能进入发布文案。
- 未经品牌负责人确认时，不能声明品牌语调已批准。

## Evidence Boundary

证据等级保持 `L2-fixture-or-dry-run`。本案例只证明语调指南结构可复核，不证明真实品牌批准、真实客户反馈或真实渠道发布效果。
