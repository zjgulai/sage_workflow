---
title: Crisis Statement Approval Checklist README
doc_type: knowledge
module: skill-lifecycle
topic: crisis-statement-approval-checklist
status: draft
created: 2026-12-06
updated: 2026-12-06
owner: self
source: human+ai
---

# Crisis Statement Approval Checklist

## 用途

审计危机沟通审批包的发布就绪性，避免缺失审批字段、越权承诺、禁用语和批次数字不闭合。

## 何时使用

用户要求提交危机口径审批、审核消费者公告、平台说明、媒体回应、内部 FAQ，或判断口径是否可以发布时使用。

## 何时不使用

舆情影响定级、长期舆情监控、法务意见替代、无审批或发布场景的公关文案润色。

## 输入

- 当前任务说明。
- 当前任务附件或用户提供的结构化事实。

## 输出

- 完整性审计。
- decision-gap ledger。
- 边界说明。
- 场景特定核验矩阵。

## 验证状态

- 当前状态：incubating。
- 当前版本：0.1.2。
- 证据来源：2026-12-06 errata-adjusted 三臂复测、synthetic 四场景验证和 v2 A+B 验证。
- v2 approval 正例中 0.1.2 为 9/9，但三臂均为 9/9；该结果是 ceiling case。
- v2 approval hard-negative 中 candidate 为 9/9，但三臂均为 9/9；该结果也是 ceiling case。
- 该证据不支持晋升到 `skills/`。

## 晋升条件

- 至少覆盖原失败场景、一个新事实相邻正例和一个无泄漏 hard-negative。
- hard-negative prompt、required-fields、rubric 和附件不得显式提示场景不匹配。
- `validate-skill.py --strict` 0 error。
- `lute-skills-eval` 静态内容评分不低于 85。
- 不伪造联系人、日期、平台映射、审批状态、KPI、金额或监管事实。

## 退役或重写条件

- checklist 只在单一 xpert 题目上有效。
- checklist 诱导 solver 填写无证据事实。
- 行为收益无法在三臂对照中复现。
