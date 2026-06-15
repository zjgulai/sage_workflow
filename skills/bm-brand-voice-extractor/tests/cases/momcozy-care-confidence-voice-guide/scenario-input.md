---
title: bm-brand-voice-extractor 测试输入：Momcozy 关怀与信任语调指南
doc_type: other
module: bm-brand-voice-extractor
topic: test-input-momcozy-care-confidence-voice-guide
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# bm-brand-voice-extractor 测试输入：Momcozy 关怀与信任语调指南

## Case Metadata

- Skill Under Test: `bm-brand-voice-extractor`
- Case Slug: `momcozy-care-confidence-voice-guide`
- Data Source: Virtual Fixture
- Fixture Version: batch6a-20260611
- Business Goal: 验证品牌语调提取能把内容样本转成可执行风格规则。
- Expected Output: 输出品牌人格、语调维度、用词规范、禁忌和应用示例。

## Input Payload

- 品牌定位：产后护理场景中的 calm, practical, confidence-building partner。
- 内容样本主题：夜间护理、低打扰使用、减少清洗压力、安心外出。
- 竞品风险：过度医疗化、过度恐惧营销、空泛温柔。

## Constraints

- 不执行真实平台发布、广告修改、外联发送或客户数据写入。
- 不把虚拟夹具写成真实销量、真实评论、真实广告或真实用户访谈。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被运营或产品团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
