---
title: gtm-icp-profiler 测试输入：Momcozy 产后人群 ICP 分层
doc_type: other
module: gtm-icp-profiler
topic: test-input-momcozy-postpartum-icp-segmentation
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# gtm-icp-profiler 测试输入：Momcozy 产后人群 ICP 分层

## Case Metadata

- Skill Under Test: `gtm-icp-profiler`
- Case Slug: `momcozy-postpartum-icp-segmentation`
- Data Source: Virtual Fixture
- Fixture Version: batch6a-20260611
- Business Goal: 验证 ICP 画像能区分人群、场景、痛点和触达渠道。
- Expected Output: 输出 ICP 卡片、排除人群、购买动机、渠道建议和证据缺口。

## Input Payload

- 产品方向：夜间泵奶降噪配件。
- 用户场景：产后 0-6 个月，夜间喂养频繁，伴侣和婴儿睡眠敏感。
- 渠道假设：Amazon 搜索、TikTok 短视频、DTC 教育页、邮件复购。
- 禁止虚构真实客户数据。

## Constraints

- 不执行真实平台发布、广告修改、外联发送或客户数据写入。
- 不把虚拟夹具写成真实销量、真实评论、真实广告或真实用户访谈。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被运营或产品团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
