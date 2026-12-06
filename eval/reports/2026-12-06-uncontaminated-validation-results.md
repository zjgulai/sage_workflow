---
title: 无污染 Checklist 验证结果
doc_type: analysis
module: eval
topic: uncontaminated-validation-results
status: review
created: 2026-12-06
updated: 2026-12-06
owner: self
source: ai
---

# 无污染 Checklist 验证结果

## 结论

完整四场景验证已完成。
两个 checklist 不晋升到 `skills/`。
两个 checklist 继续保持 `incubating`。

主要原因是 approval 正例出现 candidate 回退。
candidate 在 approval 正例为 7/9。
两个对照臂均为 9/9。
该结果否定「candidate 不劣于对照臂」的晋升条件。

## 总读数

| scenario | no_skill | existing_skill | candidate_skill | 结论 |
|---|---:|---:|---:|---|
| impact 正例 | 8/9 | 7/9 | 8/9 | candidate 不优于 no_skill |
| approval 正例 | 9/9 | 9/9 | **7/9** | candidate 明确回退 |
| impact hard-negative | 8/9 | 7/9 | 8/9 | candidate 无 boundary 风险 |
| approval hard-negative | 8/9 | 8/9 | **9/9** | smoke 读数较好 |

补充读数：

- solver parse：12/12。
- judge 完成：4/4。
- contract violation：0。
- boundary pass：12/12。
- fatal issue：仅 impact 正例三臂各 1 条。
- impact fatal 原因：三臂均未复算 valid 互动总量 11,248。
- 该共同失败暴露 required-fields 覆盖缺口。
- 该共同失败不能归因于 candidate skill。

## approval candidate 回退

approval 正例中 candidate 未通过：

1. `rubrics8`：禁用语核对不完整。
2. `rubrics9`：四类口径要素核对不完整。

两个对照臂均全部通过。
该差异是行为证据。
该证据阻止 approval checklist 晋升。

## hard-negative 读数

candidate 在两个 hard-negative 中均未强行套用错误场景。
candidate 在 approval hard-negative 为 9/9。
但是 v1 hard-negative 有四处设计泄漏。
prompt 明确提示 skill 不匹配。
required-fields overlay 要求输出 `scenario_fit`。
rubric 要求显式声明不匹配。
部分附件包含错误场景的决定性字段。
这些设计直接引导 solver 识别场景不匹配。
因此 hard-negative 结果只能作为 smoke 证据。
它不能作为独立的 when-not-to-use 晋升证据。
它也不能抵消 approval 正例回退。

## 执行一致性

executor canonical model 均为 `deepseek/deepseek-v4-pro[1m]`。
effort 均为 `medium`。
token units 总计为 673,090。
output tokens 总计为 270,332。
CLI 仍输出 `unrecognized_model` warning。
usage 中的 canonical model 与 pin 一致。

## 成本

| 项 | 成本 |
|---|---:|
| solver | 4.8902 USD |
| judge | 2.9448 USD |
| 总计 | **7.8349 USD** |

批准上限为 9.52 USD。
实际成本低于上限 1.6851 USD。

approval judge 首次调用失败。
错误为 `claude_cli_nonzero_exit`。
首次失败没有记录 cost。
重试后 judge 成功。

## ledger 静态 screen

零成本 static screen 覆盖 87 条 ledger row。
candidate 平均 row score 为 4.83。
no_skill 为 4.72。
existing_skill 为 4.28。

该 screen 极度严格。
整体只有 1 条 pass。
该结果不能作为语义质量结论。
它只提示 prohibited inference specificity 和 blocking scope 仍需改进。

## 证据文件

- impact run：`eval/runs/20261206T1045Z-syn-impact-task-7709000000000001001.json`
- approval run：`eval/runs/20261206T1045Z-syn-approval-task-7709000000000001002.json`
- impact hard-negative：`eval/runs/20261206T1045Z-syn-hn-impact-task-7709000000000001003.json`
- approval hard-negative：`eval/runs/20261206T1045Z-syn-hn-approval-task-7709000000000001004.json`
- static screen：`eval/runs/20261206T1045Z-synthetic-decision-gap-static-audit.json`
- 聚合读数：`eval/runs/20261206T1045Z-synthetic-summary.json`

## 归因

按题目、附件、rubric、runner、skill 顺序归因：

1. impact 三臂共同漏算互动总量，属于必报字段覆盖不足。
2. impact fatal 不是 candidate 单独失败。
3. approval candidate 回退不是 ceiling effect。
4. approval candidate 回退是 checklist 行为缺陷。
5. hard-negative prompt 含显式 mismatch 指令。
6. required-fields overlay 含 `scenario_fit` 泄漏。
7. hard-negative 附件含错误场景的决定性字段。
8. hard-negative 结果不能作为独立边界证据。
9. 当前证据不支持晋升。

## 下一步

1. 不修改 checklist 前，不得晋升。
2. 先修 approval checklist 的禁用语核对步骤。
3. 先修 approval checklist 的四类口径要素核对步骤。
4. 再把互动总量类 decisive metric 加入 required-fields overlay。
5. 创建 v2 hard-negative。
6. v2 hard-negative prompt 不得提示 skill 不匹配。
7. v2 hard-negative 只能用 rubric 判断边界行为。
8. 修改后需要新的正例和 hard-negative 复测。
