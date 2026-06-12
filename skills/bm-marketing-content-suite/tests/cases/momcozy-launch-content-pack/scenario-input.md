---
title: bm-marketing-content-suite 测试输入：Momcozy 上市内容包
doc_type: other
module: bm-marketing-content-suite
topic: test-input-momcozy-launch-content-pack
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# bm-marketing-content-suite 测试输入：Momcozy 上市内容包

## Case Metadata

- Skill Under Test: `bm-marketing-content-suite`
- Case Slug: `momcozy-launch-content-pack`
- Data Source: Virtual Fixture
- Fixture Version: batch6a-20260611
- Business Goal: 验证内容套件能按渠道输出一致但不重复的营销素材。
- Expected Output: 输出广告、社媒、邮件、落地页和视频脚本的结构化内容包。

## Input Payload

- 产品方向：夜间泵奶降噪配件。
- 品牌语调：calm, practical, confidence-building。
- 渠道：Meta ad、TikTok organic、Email、DTC landing page。
- 约束：不能承诺医疗效果，不能声称真实用户结果。

## Constraints

- 不执行真实平台发布、广告修改、外联发送或客户数据写入。
- 不把虚拟夹具写成真实销量、真实评论、真实广告或真实用户访谈。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被运营或产品团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
