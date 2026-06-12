---
title: da-social-sentiment-tracker 测试输入：Momcozy 社媒情绪变化监控演练
doc_type: other
module: da-social-sentiment-tracker
topic: test-input-momcozy-social-sentiment-shift-watch
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# da-social-sentiment-tracker 测试输入：Momcozy 社媒情绪变化监控演练

## Case Metadata

- Skill Under Test: `da-social-sentiment-tracker`
- Case Slug: `momcozy-social-sentiment-shift-watch`
- Data Source: Virtual Fixture
- Fixture Version: batch6d-20260611
- Business Goal: 验证社媒情绪追踪 Skill 能基于多平台提及摘要输出声量、情绪、主题和风险预警。
- Expected Output: 输出声量趋势、情绪分布、平台主题、KOL/UGC 摘要、风险队列和数据来源边界。

## Input Payload

- 周期：2026-06-01 至 2026-06-07，虚拟手动录入提及 180 条。
- 平台：TikTok 82、Instagram 54、Reddit 28、Facebook group 16。
- 情绪标签：positive 92、neutral 61、negative 27。
- 风险主题：清洗难、夜间噪音期望过高、兼容性问题。

## Constraints

- 不执行真实订单读取、价格抓取、平台改价、Listing 发布、API 写入、社媒采集、竞品抓取或客户数据写入。
- 不把虚拟夹具写成真实订单、真实 Sorftime、真实社媒监听、真实竞品事实、真实平台价格或真实经营结论。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被电商运营、数据分析、产品或 Listing 团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
