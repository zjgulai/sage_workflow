---
title: ecom-csv-processor 测试输出：Momcozy 多平台订单 CSV 清洗演练
doc_type: other
module: ecom-csv-processor
topic: test-output-momcozy-multi-platform-order-csv-cleaning
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# ecom-csv-processor 测试输出：Momcozy 多平台订单 CSV 清洗演练

## Verdict

- Result: pass
- Confidence: medium
- Rationale: 案例覆盖 `ecom-csv-processor` 的核心输出边界，并保持 L2 fixture/dry-run 证据标签。

## Output

- 标准字段映射为 order_id、order_date、platform、sku_id、quantity、amount、refund_amount 和 is_test_order。
- 重复订单进入 remove queue，缺 SKU 进入 manual mapping queue，测试订单进入 exclude queue。
- 数据质量报告标注有效记录数、异常率、字段缺失率和下游可用性。
- 建议清洗后交给 `ecom-daily-report`、`ecom-monthly-review` 或 `ecom-promo-analysis` 使用。

## Evidence Trace

- 案例覆盖字段映射、多平台合并、异常检测和质量报告。
- 输出不声称处理过真实订单 CSV 或真实客户数据。

## Assumptions

- 输入为虚拟夹具，只能用于可复核案例演练。
- 真实执行前需要补齐授权平台数据、订单 CSV、价格 API 日志、Sorftime 导出、社媒监听导出、竞品截图、PIM/CMS 发布记录或业务审批。

## Missing Inputs

- 没有真实平台导出文件。
- 没有外部系统执行日志或审批记录。

## Follow-up Actions

- 若需要升级到 L3，抽取确定性字段校验、计算公式、格式转换、provider fallback 或 JSON schema 回归测试。
- 若需要真实验证，补充脱敏真实数据并保留采集日期、来源和授权边界。
