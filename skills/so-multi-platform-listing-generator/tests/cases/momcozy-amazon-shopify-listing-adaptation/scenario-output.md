---
title: so-multi-platform-listing-generator 测试输出：Momcozy Amazon 与 Shopify Listing 适配演练
doc_type: other
module: so-multi-platform-listing-generator
topic: test-output-momcozy-amazon-shopify-listing-adaptation
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# so-multi-platform-listing-generator 测试输出：Momcozy Amazon 与 Shopify Listing 适配演练

## Verdict

- Result: pass
- Confidence: medium
- Rationale: 案例覆盖 `so-multi-platform-listing-generator` 的核心输出边界，并保持 L2 fixture/dry-run 证据标签。

## Output

- Amazon 版本聚焦关键词、前 80 字符信息密度、5 bullets 和 backend keyword 待补字段。
- Shopify 版本聚焦品牌教育、routine modules、FAQ、bundle suggestion 和软 CTA。
- 平台差异说明：Amazon 更偏搜索转化，Shopify 更偏场景教育和组合购买。
- 发布前检查包括 claim review、图片规格、合规词、库存、价格和本地化字段。

## Evidence Trace

- 案例覆盖跨平台内容适配和平台差异化。
- 输出不声明 Listing 已发布、审核通过或真实转化提升。

## Assumptions

- 输入为虚拟夹具，只能用于可复核案例演练。
- 真实执行前需要补齐授权平台数据、订单 CSV、价格 API 日志、Sorftime 导出、社媒监听导出、竞品截图、PIM/CMS 发布记录或业务审批。

## Missing Inputs

- 没有真实平台导出文件。
- 没有外部系统执行日志或审批记录。

## Follow-up Actions

- 若需要升级到 L3，抽取确定性字段校验、计算公式、格式转换、provider fallback 或 JSON schema 回归测试。
- 若需要真实验证，补充脱敏真实数据并保留采集日期、来源和授权边界。
