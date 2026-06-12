---
title: mkt-ad-creative 测试输入：Momcozy TikTok 与 Meta 广告创意组
doc_type: other
module: mkt-ad-creative
topic: test-input-momcozy-tiktok-meta-ad-creative-drill
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# mkt-ad-creative 测试输入：Momcozy TikTok 与 Meta 广告创意组

## Case Metadata

- Skill Under Test: `mkt-ad-creative`
- Case Slug: `momcozy-tiktok-meta-ad-creative-drill`
- Data Source: Virtual Fixture
- Fixture Version: batch6c-20260611
- Business Goal: 验证广告创意 Skill 能按平台、角度和测试假设输出多版本广告创意。
- Expected Output: 输出广告角度、Hook、主文案、标题、CTA、A/B 测试假设和合规边界。

## Input Payload

- 产品：夜间泵奶低打扰配件。
- 受众：产后 0-6 个月、夜间喂养频繁、重视安静和快速清洗的用户。
- 平台：TikTok short video，Meta feed/reels。
- 禁用：医疗效果承诺、真实用户证言伪造、夸大降噪数字。

## Constraints

- 不执行真实广告投放、邮件发送、外联发送、CMS 发布、实验上线、订单读取或客户数据写入。
- 不把虚拟夹具写成真实广告、真实邮件、真实订单、真实竞品事实、真实转化率或真实用户反馈。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被营销、增长或电商运营团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
