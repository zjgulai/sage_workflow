---
title: seo-technical-audit 测试输入：Momcozy 技术 SEO 就绪度审计
doc_type: other
module: seo-technical-audit
topic: test-input-momcozy-technical-seo-readiness-audit
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# seo-technical-audit 测试输入：Momcozy 技术 SEO 就绪度审计

## Case Metadata

- Skill Under Test: `seo-technical-audit`
- Case Slug: `momcozy-technical-seo-readiness-audit`
- Data Source: Virtual Fixture
- Fixture Version: batch6b-20260611
- Business Goal: 验证技术 SEO 审计能把 crawl、CWV、robots、sitemap 和 schema 问题转成 P0/P1/P2 队列。
- Expected Output: 输出 indexability、CWV、schema、sitemap、robots、priority queue 和复测步骤。

## Input Payload

- 模拟 crawl：12 个产品页 noindex，8 个旧 URL 404，3 个 canonical 指向错误。
- 性能：移动端 LCP 3.8s，INP 260ms，CLS 0.08。
- 配置：robots.txt 误挡 /collections/，sitemap 更新时间早于最近一次页面上线。
- Schema：Product 缺 offers.priceCurrency，FAQPage 有 2 个空答案。

## Constraints

- 不执行真实平台发布、广告修改、外联发送、供应链下单、物流订舱、站点发布或客户数据写入。
- 不把虚拟夹具写成真实销量、真实评论、真实广告、真实库存、真实供应商或真实 SEO 数据。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被运营、SEO 或供应链团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
