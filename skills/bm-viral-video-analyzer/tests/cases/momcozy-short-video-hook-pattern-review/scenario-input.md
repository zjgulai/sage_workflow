---
title: bm-viral-video-analyzer 测试输入：Momcozy 短视频 Hook 模式复盘演练
doc_type: other
module: bm-viral-video-analyzer
topic: test-input-momcozy-short-video-hook-pattern-review
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# bm-viral-video-analyzer 测试输入：Momcozy 短视频 Hook 模式复盘演练

## Case Metadata

- Skill Under Test: `bm-viral-video-analyzer`
- Case Slug: `momcozy-short-video-hook-pattern-review`
- Data Source: Virtual Fixture
- Fixture Version: batch6e-20260611
- Business Goal: 验证短视频分析 Skill 能从虚拟内容摘要中提炼 hook taxonomy、留存风险、CTA 模式和复用建议。
- Expected Output: 输出 hook 分类、前三秒风险、内容结构、CTA 复用清单和不确定性边界。

## Input Payload

- 样本：6 条 TikTok/Reels 虚拟脚本摘要，主题为 night routine accessory。
- 指标：3 秒留存 52%-71%，完播率 18%-34%，CTA 点击率 0.8%-2.6%。
- 观察：高留存脚本开头直接展示夜间痛点，低留存脚本先讲品牌背景。
- 约束：不读取真实平台后台，不声称预测病毒传播或真实转化。

## Constraints

- 不执行真实平台读取、上架发布、供应商询价、设计交付、生产打样、商标清查、趋势预测或业务审批。
- 不把虚拟夹具写成真实市场事实、真实平台数据、真实客户证据、真实供应链能力或真实商业结论。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被产品、品牌、选品、SEO、供应链或运营团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
