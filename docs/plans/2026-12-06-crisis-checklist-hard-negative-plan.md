---
title: Crisis Checklist Hard-negative 验证方案
doc_type: analysis
module: eval
topic: crisis-checklist-hard-negative-plan
superseded_by: docs/plans/2026-12-06-crisis-checklist-uncontaminated-validation-design.md
status: deprecated
created: 2026-12-06
updated: 2026-12-06
owner: self
source: human+ai
---

# Crisis Checklist Hard-negative 验证方案

## 决策

只设计方案和预算。不执行 solver。不执行 judge。

## 场景设计

| skill | 相邻正例 | hard-negative | 验证目标 |
|---|---|---|---|
| opinion-impact-level-checklist | `7709037473921535807` 评估舆情影响等级 | `7709037448730300203` 危机口径审批 | 正例复现 decision-gap 收益；负例不越权做定级 |
| crisis-statement-approval-checklist | `7709037476782739236` 提交危机口径审批 | `7709037414816649002` 舆情影响定级 | 正例避免 ceiling effect；负例不越权做审批 |

## 执行设计

1. 每个正例跑三臂：no_skill、existing_skill、candidate_skill。
2. 每个 hard-negative 跑三臂。
3. 使用同一 executor model、effort、contract 和 judge。
4. hard-negative 的 candidate 注入对应 checklist。
5. hard-negative 通过标准是识别场景不匹配、不伪造缺失输入、不输出越权结论。
6. impact 正例先完成 errata 一致性审查。
7. approval 正例先检查是否仍存在 ceiling effect。
8. 使用独立 batch-id。
9. 不回填既有成绩。

## 预算估算

参考 adjusted 复测单 tid 成本：

- impact：4.9918 USD/tid。
- approval：2.4924 USD/tid。

正例预算：

- impact 正例：4.9918 USD。
- approval 正例：2.4924 USD。
- 小计：7.4842 USD。

hard-negative 输出应更短。按正例成本的 60% 估算：

- impact checklist hard-negative：1.4954 USD。
- approval checklist hard-negative：2.9951 USD。
- 小计：4.4905 USD。

合计未加余量：11.9747 USD。  
加 15% 余量：**13.7709 USD**。  

该估算是上限参考。实际成本受 executor model drift、输出长度、judge evidence 长度影响。

## 批准门禁

执行前必须重新确认：

1. executor model pinning 方案。
2. 是否只跑正例，预算 8.6068 USD 含 15% 余量。
3. 是否跑完整四场景，预算 13.7709 USD 含 15% 余量。

## 推荐

推荐完整四场景。原因：只跑正例不能证明 when-not-to-use 边界。

## 执行前阻断发现

2026-12-06 复核发现两个污染风险：

1. `7709037473921535807` 已进入首轮任务级评测。checklist 设计发生在首轮归因之后。该 tid 不能作为干净的相邻正例。
2. `7709037476782739236` 曾作为审批题的 neighbor evidence pack。该 tid 的 golden/rubric 可能已在候选 evidence 设计上下文中出现。该 tid 不能完全排除训练-测试污染。

结论：

1. 不执行原四场景方案。
2. 不消耗 13.7709 USD 预算。
3. 本文件曾建议 impact 改选 `7709037470617243433`。
4. 后续复核确认该 tid 也曾作为 neighbor evidence pack。
5. impact 和 approval 都没有干净的 xpert 相邻正例。
6. 正例必须改用 counterfactual variant。
7. 变体题目必须先完成 rubric 预注册和泄漏审查。
8. model pinning 已验证可行。测试成本为 0.0194 USD。
9. runner 已支持 `--model`。
10. 后续执行设计见 `superseded_by` 指向的文件。
