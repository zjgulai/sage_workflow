---
title: seo-content-optimizer 测试输入：Momcozy 内容刷新 Brief
doc_type: other
module: seo-content-optimizer
topic: test-input-momcozy-content-refresh-brief
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# seo-content-optimizer 测试输入：Momcozy 内容刷新 Brief

## Case Metadata

- Skill Under Test: `seo-content-optimizer`
- Case Slug: `momcozy-content-refresh-brief`
- Data Source: Virtual Fixture
- Fixture Version: batch6b-20260611
- Business Goal: 验证内容优化器能把页面现状、关键词和用户意图转成可执行 SEO 内容更新。
- Expected Output: 输出 title/meta、H1/H2、内容缺口、内部链接、FAQ 和禁用声明。

## Input Payload

- 页面：/products/quiet-pump-accessory，当前正文仅 220 字，缺 FAQ 和内部链接。
- 关键词：quiet breast pump accessory、night pumping routine、hands-free pumping accessories。
- 用户意图：了解夜间低打扰使用、清洗步骤、兼容性和外出收纳。
- 禁止声称页面已发布或排名已提升。

## Constraints

- 不执行真实平台发布、广告修改、外联发送、供应链下单、物流订舱、站点发布或客户数据写入。
- 不把虚拟夹具写成真实销量、真实评论、真实广告、真实库存、真实供应商或真实 SEO 数据。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被运营、SEO 或供应链团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
