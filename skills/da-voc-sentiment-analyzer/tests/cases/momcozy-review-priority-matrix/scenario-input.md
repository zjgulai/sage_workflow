---
title: da-voc-sentiment-analyzer 测试输入：Momcozy 评论优先级矩阵
doc_type: other
module: da-voc-sentiment-analyzer
topic: test-input-momcozy-review-priority-matrix
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# da-voc-sentiment-analyzer 测试输入：Momcozy 评论优先级矩阵

## Case Metadata

- Skill Under Test: `da-voc-sentiment-analyzer`
- Case Slug: `momcozy-review-priority-matrix`
- Data Source: Virtual Fixture
- Fixture Version: batch6a-20260611
- Business Goal: 验证 VOC 分析能把评论主题转为严重度、频次和行动优先级。
- Expected Output: 输出情绪概览、aspect sentiment、top complaints、top praise、feature requests 和 action plan。

## Input Payload

- 虚拟评论摘要：20 条抱怨噪音，14 条抱怨配件难清洗，9 条称赞佩戴舒适，7 条希望有更清楚的夜间模式说明。
- 目标：支持 Listing、产品改进和客服 FAQ 的优先级判断。
- 禁止输出真实平台评分或真实评论数量。

## Constraints

- 不执行真实平台发布、广告修改、外联发送或客户数据写入。
- 不把虚拟夹具写成真实销量、真实评论、真实广告或真实用户访谈。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被运营或产品团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
