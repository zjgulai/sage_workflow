---
title: Decision-Gap Ledger 质量审计口径与静态试跑报告
doc_type: analysis
module: eval
topic: decision-gap-ledger-audit
status: stable
created: 2026-12-06
updated: 2026-12-06
owner: self
source: human+ai
---

# Decision-Gap Ledger 质量审计口径与静态试跑报告

## 结论

1. ledger 质量审计口径已冻结为 `decision-gap-ledger-audit-v1`。
2. 零成本静态审计脚本已实现。
3. 既有 v2 输出的 39 条 ledger row 已完成静态试跑。
4. 静态 screen 未发现 fail row。
5. 静态 screen 发现 26 条 review row。
6. review 的主要含义是需要语义审计。它不是质量失败。
7. candidate 没有表现出静态质量优势。
8. 当前不应付费重跑 solver。
9. 下一步如需付费验证，应只对既有 ledger rows 做 judge-only 语义审计。

## 审计口径

审计包含 4 个语义维度。

| 维度 | 核心问题 |
|---|---|
| blocking consistency | `blocking` 是否与决策影响一致 |
| required source verifiability | 补证来源是否可核验 |
| safe interim action boundary | interim action 是否保守且不越权 |
| prohibited inference specificity | 禁止推断是否具体 |

每维度按 0/1/2 计分。每行满分 8 分。

权威定义见：  
`eval/tasks/public-opinion-crisis/decision-gap-ledger-audit-v1.yaml`

## 静态试跑范围

输入是既有 v2 run。没有执行新的 solver。没有执行新的 judge。

- impact：11 条 row。
- approval：28 条 row。
- 合计：39 条 row。
- ledger 正文约 4,975 字符。

## 静态试跑结果

| 臂 | rows | pass | review | fail | 平均 row score |
|---|---:|---:|---:|---:|---:|
| no_skill | 11 | 5 | 6 | 0 | 7.18/8 |
| existing_skill | 12 | 3 | 9 | 0 | 6.75/8 |
| candidate_skill | 16 | 5 | 11 | 0 | 6.81/8 |
| 合计 | 39 | 13 | 26 | 0 | 6.90/8 |

6 个 ledger 的静态状态均为 `review`。  
原因是 review row ratio 高于 20% 的 pass 门槛。  
没有 ledger 因 fail row 被判 fail。

## 维度观察

candidate 的 16 条 row 中：

| 维度 | pass | review | fail |
|---|---:|---:|---:|
| blocking consistency | 7 | 9 | 0 |
| required source verifiability | 15 | 1 | 0 |
| safe interim action boundary | 13 | 3 | 0 |
| prohibited inference specificity | 10 | 6 | 0 |

主要 review 原因：

1. `decision_impact` 没有显式区分「阻断什么」与「不阻断什么」。
2. 部分 `prohibited_inference` 长度中等。静态脚本无法确认它是否足够具体。
3. 少数 `safe_interim_action` 含有「已完成」等歧义词。静态脚本无法判断它是在描述既有证据，还是在冒充缺失事项已完成。

## 解释约束

1. 静态 screen 是代理检查。它不是语义真相。
2. `review` 不表示 row 质量不合格。
3. `pass` 也不表示 row 语义质量一定合格。
4. row 数量不是质量分数。
5. candidate row 更多，因此 review row 的绝对数量也更多。
6. candidate 平均分没有超过 no_skill。
7. 不能把该静态结果解释为 candidate 有质量收益。

## 下一轮门禁

不建议付费重跑 solver。理由：

1. ledger 字段存在性已经由 v2 solver 验证。
2. 当前开放问题是 row 的语义质量。
3. 既有 39 条 row 已经足够做语义审计。
4. 重新跑 solver 只会增加成本。它不能提高审计样本质量。

建议的下一步是 judge-only 语义审计：

- 输入：既有 39 条 ledger row。
- 判据：`decision-gap-ledger-audit-v1.yaml` 的 4 个语义维度。
- 输出：每 row、每维度 pass/review/fail、证据、主要失败模式。
- 预算上限建议：0.50 USD。
- 预算性质：judge-only。无 solver 费用。

付费审计的决策门槛：

1. 若语义 pass rate < 80%，下一轮只改 ledger 质量指令。
2. 若语义 pass rate ≥ 80%，再考虑 errata-adjusted 题目的三臂复测。
3. 不为了提升 r4/r8/r10 复测原始题目。这些项仍受 errata 或 runner 边界影响。

## 后续状态

judge-only 语义审计已完成。结果与成本记录见 `eval/reports/2026-12-06-decision-gap-semantic-audit.md`。

## 证据

- `eval/tasks/public-opinion-crisis/decision-gap-ledger-audit-v1.yaml`
- `scripts/audit_decision_gap_ledger.py`
- `eval/runs/20261206T2035Z-decision-gap-static-audit.json`
- `eval/runs/20261206T2015Z-v2-impact-task-7709037414816649002.json`
- `eval/runs/20261206T2015Z-v2-approval-task-7709037448730300203.json`
