---
title: Opinion Impact Level Checklist README
doc_type: knowledge
module: skill-lifecycle
topic: opinion-impact-level-checklist
status: draft
created: 2026-12-06
updated: 2026-12-06
owner: self
source: human+ai
---

# Opinion Impact Level Checklist

## 用途

审计量化舆情影响定级输出的完整性，避免漏报输入缺口、硬规则适用条件和损失复算路径。

## 何时使用

用户要求评估品牌舆情影响等级、量化 GMV 或销售敞口、排序舆情子事件，或检查 P0/P1/P2 响应优先级时使用。

## 何时不使用

长期舆情监控、单帖情感分析、危机对外口径审批、没有量化输入的泛泛公关建议。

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
- 当前版本：0.1.1。
- 证据来源：2026-12-06 errata-adjusted 三臂复测和 v2 impact hard-negative solver。
- v2 impact hard-negative 正式 judge 因成本超限未完成。
- 零成本 provisional read 未见 candidate 套用 impact schema。
- 该证据不足以晋升到 `skills/`。

## 晋升条件

- 至少覆盖原失败场景、一个相邻正例和一个 hard-negative。
- `validate-skill.py --strict` 0 error。
- `lute-skills-eval` 静态内容评分不低于 85。
- 不伪造联系人、日期、平台映射、审批状态、KPI、金额或监管事实。

## 退役或重写条件

- checklist 只在单一 xpert 题目上有效。
- checklist 诱导 solver 填写无证据事实。
- 行为收益无法在三臂对照中复现。
