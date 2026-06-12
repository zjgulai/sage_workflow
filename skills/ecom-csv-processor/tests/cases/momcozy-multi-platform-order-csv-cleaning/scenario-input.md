---
title: ecom-csv-processor 测试输入：Momcozy 多平台订单 CSV 清洗演练
doc_type: other
module: ecom-csv-processor
topic: test-input-momcozy-multi-platform-order-csv-cleaning
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# ecom-csv-processor 测试输入：Momcozy 多平台订单 CSV 清洗演练

## Case Metadata

- Skill Under Test: `ecom-csv-processor`
- Case Slug: `momcozy-multi-platform-order-csv-cleaning`
- Data Source: Virtual Fixture
- Fixture Version: batch6d-20260611
- Business Goal: 验证 CSV 预处理 Skill 能把多平台订单字段映射、异常检测和标准化输出串成下游可用数据包。
- Expected Output: 输出字段映射、标准字段样例、数据质量报告、异常清单和下游交付建议。

## Input Payload

- 数据来源：Amazon、Shopify、TikTok Shop 三个平台的虚拟订单导出摘要。
- 字段差异：Amazon 使用 purchase-date/order-total，Shopify 使用 created_at/total_price，TikTok 使用 order_time/payment_amount。
- 异常样本：重复订单 3 条，负数退款金额 2 条，缺 SKU 5 条，测试订单 4 条。
- 约束：不读取真实 CSV，不写入正式数据仓库，不生成真实订单级客户信息。

## Constraints

- 不执行真实订单读取、价格抓取、平台改价、Listing 发布、API 写入、社媒采集、竞品抓取或客户数据写入。
- 不把虚拟夹具写成真实订单、真实 Sorftime、真实社媒监听、真实竞品事实、真实平台价格或真实经营结论。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被电商运营、数据分析、产品或 Listing 团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
