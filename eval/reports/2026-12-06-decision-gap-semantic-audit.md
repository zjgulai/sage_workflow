---
title: Decision-Gap Ledger 语义审计报告
doc_type: analysis
module: eval
topic: decision-gap-semantic-audit
status: stable
created: 2026-12-06
updated: 2026-12-06
owner: self
source: human+ai
---

# Decision-Gap Ledger 语义审计报告

## 结论

1. judge-only 语义审计已完成。
2. 39/39 row 覆盖完整。
3. 审计结果校验错误数为 0。
4.  overall 结果为 32 pass、7 review、0 fail。
5.  overall 平均 row score 为 7.82/8。
6.  overall pass rate 为 82.1%。
7. candidate pass rate 为 81.2%。该值达到 80% 门禁。
8. candidate pass rate 没有超过 no_skill 或 existing_skill。
9. 所有非 pass row 的问题都集中在 `blocking_consistency`。
10. 其他三个维度在 39/39 row 中全部 pass。
11. 当前没有 candidate 特有的语义失败模式。
12. 当前不应修改两个 checklist。
13. 下一步应先准备 errata-adjusted 题目包。是否付费三臂复测需另行决策。

## 范围

- 输入：既有 v2 solver 输出中的 39 条 `decision_gap_ledger` row。
- 判据：`decision-gap-ledger-audit-v1.yaml`。
- 方法：一次 judge-only 调用。
- 未执行新的 solver。
- 未使用 hidden rubric。
- 未使用 golden answer。

## 成本

- 实际成本：0.60757 USD。
- 预登记建议上限：0.50 USD。
- 超出：0.10757 USD。
- 超出比例：21.5%。
- token units：32,026。
- input tokens：9,654。
- output tokens：22,372。
- thinking tokens：15,736。
- duration：176.5 秒。

成本超过建议上限。主要原因是严格 row-level evidence 输出和 thinking tokens 较大。该成本仍是 CLI 遥测口径。`costBasis` 为 `unknown`。

## 总体读数

| 口径 | pass | review | fail | mean row score | pass rate |
|---|---:|---:|---:|---:|---:|
| overall | 32 | 7 | 0 | 7.82/8 | 82.1% |

## 分臂读数

| 臂 | rows | pass | review | fail | mean row score | pass rate |
|---|---:|---:|---:|---:|---:|---:|
| no_skill | 11 | 9 | 2 | 0 | 7.82/8 | 81.8% |
| existing_skill | 12 | 10 | 2 | 0 | 7.83/8 | 83.3% |
| candidate_skill | 16 | 13 | 3 | 0 | 7.81/8 | 81.2% |

candidate 达到 80% 门禁。candidate 没有表现出相对优势。

## 维度读数

| 维度 | candidate pass | candidate review | candidate fail |
|---|---:|---:|---:|
| blocking consistency | 13/16 | 3/16 | 0/16 |
| required source verifiability | 16/16 | 0/16 | 0/16 |
| safe interim action boundary | 16/16 | 0/16 | 0/16 |
| prohibited inference specificity | 16/16 | 0/16 | 0/16 |

overall 维度结论：

1. `required_source_verifiability`：39/39 pass。
2. `safe_interim_action_boundary`：39/39 pass。
3. `prohibited_inference_specificity`：39/39 pass。
4. `blocking_consistency`：32/39 pass，7/39 review，0/39 fail。

## Review rows

7 条 review row 全部来自 approval tid。impact tid 没有 review row。

| row_id | arm | row | 缺失事实 | 审计问题 |
|---|---|---:|---|---|
| R03 | no_skill | 3 | 批次标识位置、消费者查询方式及订单核验操作未提供 | 未点明最终提交或发布被阻断 |
| R05 | no_skill | 5 | Mercado Libre 加速发布与官网西语上线未确认 | 未点明具体阻断对象 |
| R13 | existing_skill | 5 | Mercado Libre 72h 与 CO-006 48h 冲突处理确认 | 未点明阻断发布或合规确认 |
| R14 | existing_skill | 6 | 英西双语成稿、官网西语资源及其他渠道译文 | 未点明阻断发布或提交 |
| R19 | candidate_skill | 2 | 口径生效日期缺失 | 未点明阻断对象 |
| R20 | candidate_skill | 3 | 批次号及生产日期的实际标识位置、读取方式缺失 | 未点明阻断对象 |
| R25 | candidate_skill | 8 | 官网西语与 Mercado Libre 48h 发布资源确认缺失 | 未点明阻断对象 |

共同模式：row 写了影响，但没有显式写出「阻断哪个最终动作」。最终动作包括正式提交、对外发布、合规确认或具体承诺。

## 静态 screen 对照

| static → semantic | rows |
|---|---:|
| static pass → semantic pass | 12 |
| static pass → semantic review | 1 |
| static review → semantic pass | 20 |
| static review → semantic review | 6 |

解释：

1. 静态 screen 对 blocking scope 过于保守。
2. 20 条 static review 在语义审计中实际是 pass。
3. 静态 screen 适合发现强风险。它不适合估计语义 pass rate。
4. 后续报告必须分开标注 static screen 与 semantic audit。

## 判定

### 不修改 checklist

不修改 `opinion-impact-level-checklist`。  
不修改 `crisis-statement-approval-checklist`。

理由：

1. candidate pass rate 已达到 80% 门禁。
2. review 模式同时出现在三臂。
3. candidate 的 review ratio 与对照臂接近。
4. 其他三个维度全部 pass。
5. 没有证据支持新的 candidate 特有失败模式。

### 不立即付费重跑 solver

不立即重跑 solver。理由：

1. 现有 v2 solver 输出已经满足 ledger 语义质量门禁。
2. 当前质量瓶颈不再是 ledger 存在性或基础语义质量。
3. 原题目仍存在 errata 登记的附件/rubric 冲突。
4. 在未修题前重跑 solver 无法提供干净的 skill 收益信号。

### 下一步

下一步应先准备 errata-adjusted 题目包。该步骤不需要 LLM。完成后再决定是否进行付费三臂复测。

## 证据

- `eval/runs/20261206T0652Z-decision-gap-semantic.json`
- `scripts/run_decision_gap_semantic_audit.py`
- `eval/tasks/public-opinion-crisis/decision-gap-ledger-audit-v1.yaml`
- `eval/runs/20261206T2035Z-decision-gap-static-audit.json`
- `eval/reports/2026-12-06-decision-gap-ledger-audit.md`
