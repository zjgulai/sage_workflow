---
title: seo-geo-optimizer 测试输入：Momcozy AI 搜索 Schema 覆盖演练
doc_type: other
module: seo-geo-optimizer
topic: test-input-momcozy-ai-search-schema-coverage
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# seo-geo-optimizer 测试输入：Momcozy AI 搜索 Schema 覆盖演练

## Case Metadata

- Skill Under Test: `seo-geo-optimizer`
- Case Slug: `momcozy-ai-search-schema-coverage`
- Data Source: Virtual Fixture
- Fixture Version: batch6b-20260611
- Business Goal: 验证 GEO 优化器能为 AI 搜索答案覆盖生成结构化内容和 schema 计划。
- Expected Output: 输出 AI answer blocks、Product/FAQ/HowTo schema、实体覆盖和证据缺口。

## Input Payload

- 目标问题：What helps reduce noise during night pumping? How do I clean breast pump accessories quickly?
- 页面资产：产品页、清洗指南、FAQ 草稿和兼容性表。
- Schema 目标：Product、FAQPage、HowTo。
- 禁止声称已被 ChatGPT、Google AI Overviews 或 Perplexity 收录。

## Constraints

- 不执行真实平台发布、广告修改、外联发送、供应链下单、物流订舱、站点发布或客户数据写入。
- 不把虚拟夹具写成真实销量、真实评论、真实广告、真实库存、真实供应商或真实 SEO 数据。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被运营、SEO 或供应链团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
