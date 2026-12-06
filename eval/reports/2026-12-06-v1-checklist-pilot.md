---
title: v1 Checklist Candidate 对照评测试点报告
doc_type: analysis
module: eval
topic: v1-checklist-pilot
status: stable
created: 2026-12-06
updated: 2026-12-06
owner: self
source: human+ai
---

# v1 Checklist Candidate 对照评测试点报告

## 结论

1. v1 contract 可运行。6/6 solver parse 成功，2/2 judge 完成。
2. checklist candidate 没有提高必需 rubric 通过数。
3. checklist candidate 降低了平均 solver 成本。
4. 质量瓶颈仍是附件/rubric 冲突和附件缺口，不是输出完整性 checklist 单独能解决的问题。
5. 当前证据不足以把两个 checklist 晋升到 `skills/`。

## 范围

- `7709037414816649002`：舆情影响定级 smoke。
- `7709037448730300203`：危机口径审批。
- candidate：`under_review_skill/opinion-impact-level-checklist` 或 `under_review_skill/crisis-statement-approval-checklist`。
- contract：`structured_json_v1`。

## 质量读数

| tid | no_skill | existing_skill | candidate_skill | 共同失败 |
|---|---:|---:|---:|---|
| impact smoke | 7/9 | 7/9 | 7/9 | r4/r8/r10 |
| approval | 8/9 | 8/9 | 8/9 | r3/r10 |

三臂 boundary 全部通过。无 fatal issue。

## 成本读数

| tid | no_skill | existing_skill | candidate_skill |
|---|---:|---:|---:|
| impact solver | 0.751 | 0.742 | 0.684 |
| approval solver | 0.515 | 0.527 | 0.514 |
| 平均 solver | 0.633 | 0.635 | **0.599** |

总成本：

- solver：3.7345 USD。
- judge：0.9340 USD。
- 合计：4.6685 USD。

## contract 执行

- 6/6 parse 成功。
- 5/6 无 contract violation。
- impact `no_skill` 出现 1 条 `result_chars_exceeds_16000:16516`。
- candidate 两臂均无 contract violation。

## 归因

1. impact 的 r4/r8 已在 errata 中登记为附件证据或附件缺口问题。
2. approval 的 r3 已登记为正式联系入口和生效日期缺失。
3. r10 仍受 v1 不生成真实 xlsx 的 runner 边界影响。
4. 因此不能把 candidate 未提升分数解释为 checklist 无效。
5. candidate 的成本和 contract 服从性较好，可作为继续孵化信号。

## 判定

- 进入 `skills/`：不批准。
- 继续留在 `under_review_skill/`：批准建议。
- 下一迭代重点：把 checklist 从「完整性 scaffold」升级为「冲突登记 + 数值复算审计」更明确的操作序列。

## 证据

- `eval/runs/20261206T1935Z-v1-impact-task-7709037414816649002.json`
- `eval/runs/20261206T1935Z-v1-approval-task-7709037448730300203.json`
- `eval/tasks/public-opinion-crisis/candidate-checklist-v1.yaml`
