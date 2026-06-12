---
title: ecom-main-hub 测试输出：Momcozy 电商报告路由演练
doc_type: other
module: ecom-main-hub
topic: test-output-momcozy-ecom-report-routing
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# ecom-main-hub 测试输出：Momcozy 电商报告路由演练

## Verdict

- Result: pass
- Confidence: medium
- Rationale: 案例覆盖 `ecom-main-hub` 的核心输出边界，并保持 L2 fixture/dry-run 证据标签。

## Output

- 先路由到 `ecom-csv-processor` 做字段标准化和平台合并检查。
- 主要路由到 `ecom-daily-report`，因为时间跨度为 1-7 天且目标是晨会监控。
- 若包含促销标签和成本明细，再补充 `ecom-promo-analysis`。
- 不路由到 `ecom-monthly-review` 或 `ecom-quarterly-strategy`，因为周期不足。

## Evidence Trace

- 案例覆盖电商 Hub 的路由职责和时间窗口判断。
- 输出不声明真实订单文件已经处理或真实经营结论已生成。

## Assumptions

- 输入为虚拟夹具，只能用于可复核案例演练。
- 真实执行前需要补齐授权平台数据、广告报告、邮件平台日志、CRM 同意记录、订单 CSV、CMS 发布记录、实验配置或业务审批。

## Missing Inputs

- 没有真实平台导出文件。
- 没有外部系统执行日志或审批记录。

## Follow-up Actions

- 若需要升级到 L3，抽取确定性字段校验、路由规则、计算公式或 JSON schema 回归测试。
- 若需要真实验证，补充脱敏真实数据并保留采集日期、来源和授权边界。
