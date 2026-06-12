---
title: gtm-icp-profiler 测试输出：Momcozy 产后人群 ICP 分层
doc_type: other
module: gtm-icp-profiler
topic: test-output-momcozy-postpartum-icp-segmentation
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# gtm-icp-profiler 测试输出：Momcozy 产后人群 ICP 分层

## Verdict

- Result: pass
- Confidence: medium
- Rationale: 案例覆盖 `gtm-icp-profiler` 的核心输出边界，并保持 L2 fixture/dry-run 证据标签。

## Output

- Primary ICP：夜间高频泵奶且对噪音敏感的产后用户。
- Secondary ICP：准备重返职场、需要低打扰护理流程的用户。
- 排除人群：只追求最低价且不关心使用体验的用户。
- 渠道建议按意图强弱分层：Amazon 搜索高意图，TikTok 做场景教育。

## Evidence Trace

- 案例覆盖人群分层、排除条件和渠道映射。
- 输出将人群定义标注为假设画像，不冒充 CRM 数据。

## Assumptions

- 输入为虚拟夹具，只能用于可复核案例演练。
- 真实执行前需要补齐授权平台数据、脱敏 VOC、广告报告或发布审批。

## Missing Inputs

- 没有真实平台导出文件。
- 没有外部系统执行日志或审批记录。

## Follow-up Actions

- 若需要升级到 L3，抽取确定性字段校验、评分阈值或 JSON schema 回归测试。
- 若需要真实验证，补充脱敏真实数据并保留采集日期和来源。
