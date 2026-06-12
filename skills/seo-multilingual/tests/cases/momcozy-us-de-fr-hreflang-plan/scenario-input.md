---
title: seo-multilingual 测试输入：Momcozy US/DE/FR Hreflang 计划
doc_type: other
module: seo-multilingual
topic: test-input-momcozy-us-de-fr-hreflang-plan
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# seo-multilingual 测试输入：Momcozy US/DE/FR Hreflang 计划

## Case Metadata

- Skill Under Test: `seo-multilingual`
- Case Slug: `momcozy-us-de-fr-hreflang-plan`
- Data Source: Virtual Fixture
- Fixture Version: batch6b-20260611
- Business Goal: 验证多语言 SEO 能输出 URL 架构、hreflang 矩阵、canonical 和本地化风险。
- Expected Output: 输出 locale URL、hreflang tags、x-default、canonical 策略和上线检查清单。

## Input Payload

- US 页面：/products/quiet-pump-accessory。
- DE 页面：/de/products/leises-pump-zubehoer。
- FR 页面：/fr/products/accessoire-tire-lait-silencieux。
- 约束：DE/FR 文案为本地化草稿，不能用机器直译冒充已完成本地市场验证。

## Constraints

- 不执行真实平台发布、广告修改、外联发送、供应链下单、物流订舱、站点发布或客户数据写入。
- 不把虚拟夹具写成真实销量、真实评论、真实广告、真实库存、真实供应商或真实 SEO 数据。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被运营、SEO 或供应链团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
