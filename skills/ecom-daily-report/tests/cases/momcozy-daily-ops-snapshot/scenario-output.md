---
title: ecom-daily-report 测试输出：Momcozy 日常经营快照
doc_type: other
module: ecom-daily-report
topic: test-output-momcozy-daily-ops-snapshot
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# ecom-daily-report 测试输出：Momcozy 日常经营快照

## Verdict

- Result: pass
- Confidence: medium
- Rationale: 案例覆盖 `ecom-daily-report` 的核心输出边界，并保持 L2 fixture/dry-run 证据标签。

## Output

- 日报摘要：收入环比 +16.6%，订单环比 +12.7%，AOV 约 $39.87。
- 异常提醒：退款额环比上升，需要检查 Shopify 和 Amazon 退款原因。
- 库存提醒：TikTok Shop 高转化 SKU 库存偏低，进入 P0 补货/限量策略复核。
- 晨会动作：确认广告效率、退款原因、库存同步和 TOP SKU 页面状态。

## Evidence Trace

- 案例覆盖 1 天经营指标、环比、异常预警和行动建议。
- 输出只基于虚拟汇总，不声称来自真实订单 CSV 或 BI 系统。

## Assumptions

- 输入为虚拟夹具，只能用于可复核案例演练。
- 真实执行前需要补齐授权平台数据、广告报告、邮件平台日志、CRM 同意记录、订单 CSV、CMS 发布记录、实验配置或业务审批。

## Missing Inputs

- 没有真实平台导出文件。
- 没有外部系统执行日志或审批记录。

## Follow-up Actions

- 若需要升级到 L3，抽取确定性字段校验、路由规则、计算公式或 JSON schema 回归测试。
- 若需要真实验证，补充脱敏真实数据并保留采集日期、来源和授权边界。
