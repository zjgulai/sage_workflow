---
title: voc-single-post-intelligence-mining 测试输入：论坛单帖 VOC 证据图
doc_type: other
module: voc-single-post-intelligence-mining
topic: test-input-forum-post-voc-evidence-map
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# voc-single-post-intelligence-mining 测试输入：论坛单帖 VOC 证据图

## Case Metadata

- Skill Under Test: `voc-single-post-intelligence-mining`
- Case Slug: `forum-post-voc-evidence-map`
- Data Source: Virtual Fixture
- Fixture Version: batch4-20260611
- Business Goal: 验证单帖洞察 Skill 能把一个帖子和评论串转成可追溯洞察资产。
- Expected Output: 输出帖子类型、证据分层、核心发现、反直觉洞察和业务动作建议。

## Input Payload

- 主帖：用户抱怨某便携泵噪音大，但承认夜间使用频率高。
- 评论 1：推荐竞品，因为配件更好清洗。
- 评论 2：反驳说竞品续航差。
- 用户要求不要扩大到全网舆情，只分析单帖。

## Constraints

- 不写入真实客户、账号、密钥、订单或外部系统数据。
- 不执行真实外部副作用。
- 结论必须回到输入证据或明确标注为假设。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出边界清楚，不越权处理其他 Skill 的任务。
- 关键判断有证据链。
- 缺失输入和残余风险被明确列出。
