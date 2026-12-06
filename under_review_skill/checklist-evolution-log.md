---
title: Checklist Skills 演进日志
doc_type: workflow
module: skill-lifecycle
topic: crisis-checklist-evolution
status: draft
created: 2026-12-06
updated: 2026-12-06
owner: self
source: human+ai
---

# Checklist Skills 演进日志

## Round 1：decision-gap ledger

### 输入证据

本轮只使用真实评测证据，不使用直觉重写。

证据文件：

- `eval/reports/2026-12-06-v1-checklist-pilot.md`
- `eval/runs/20261206T1935Z-v1-impact-task-7709037414816649002.json`
- `eval/runs/20261206T1935Z-v1-approval-task-7709037448730300203.json`

### 观察到的事实

1. candidate 两臂的必需 rubric 通过数没有超过 no_skill。
2. candidate 两臂的 boundary 全部通过。
3. candidate 两臂没有 contract violation。
4. candidate 平均 solver 成本最低。
5. impact candidate 正确保留了黑猫 PLT-H01 的证据缺口。
6. approval candidate 正确保留了联系方式、生效日期和审批记录缺口。
7. approval candidate 明确披露了 Mercado Libre 72 小时与 CO-006 48 小时冲突。
8. judge 未报告 candidate 的确定性数值复算错误。
9. r4、r8、r3、r10 的主要归因仍是附件缺口、rubric 口径或 runner 边界。

### 提炼模式

#### P01：缺失证据没有稳定进入结构化 decision-gap ledger

- 表现：solver 会在叙述或 boundary notes 中提到缺口，但缺口不一定转化为可机器检查的决策阻塞台账。
- 根因：两个 checklist 只要求报告缺失字段，没有统一规定缺失事实、影响、阻塞状态、补证来源、安全 interim action 和禁止推断。
- 放大因素：`structured_json_v1` 使用 `additionalProperties: false`。即使 skill 要求新输出块，旧 runner schema 也不允许 solver 增加顶层 `decision_gap_ledger` 字段。
- 影响面：中。它不影响 boundary，但影响缺失证据下的决策可用性和机器审计能力。

### 明确不修改的内容

本轮不加强数值复算指令。理由：v1 judge 未报告 candidate 的确定性数值复算错误。当前没有证据支持「数值复算不足」是 candidate 的主要模式。

本轮不试图让 solver 在附件缺证时满足冲突 rubric。理由：那会破坏 boundary 原则。

### JIT 改动

1. `opinion-impact-level-checklist` 0.1.0 → 0.1.1：加入 `decision_gap_ledger` 输出块和执行顺序要求。
2. `crisis-statement-approval-checklist` 0.1.0 → 0.1.1：把缺失必填项统一为 `decision_gap_ledger` rows。
3. `scripts/prepare_task_eval_inputs.py`：新增 `structured_json_v2`；v2 在 v1 基础上加入 `decision_gap_ledger`。
4. `scripts/run_task_eval_claude.py`：在 solver schema 中加入 `decision_gap_ledger`；v2 contract 将其设为 required，并限制最多 12 条。
5. v0 与 v1 contract 保持逐字不变。schema 变更不回写旧版本。

### 验证

结构验证：

- 两个 skill 的 validator 结果均为 96 分。
- 两个 skill 均无 error。
- 两个 skill 仅有缺少 README 和 `.skill-meta/` 的结构 warning。
- v0 solver contract 与首轮 v0 输入包逐字一致。
- v1 solver contract 与已执行 v1 输入包逐字一致。
- v2 输入包生成检查通过。
- runner 对 v1 不要求 `decision_gap_ledger`，对 v2 正确要求 `decision_gap_ledger`。

v2 付费验证已执行。验证目标是 contract compliance、decision-gap 覆盖率、boundary 和成本。证据文件：

- `eval/runs/20261206T2015Z-v2-impact-task-7709037414816649002.json`
- `eval/runs/20261206T2015Z-v2-approval-task-7709037448730300203.json`
- `eval/runs/20261206T2015Z-v2-summary.json`
- `eval/reports/2026-12-06-v2-decision-gap-validation.md`

### 验证结果

1. 6/6 solver parse 成功。
2. 2/2 judge 完成。
3. candidate 两臂均包含合法 `decision_gap_ledger`。
4. candidate 的 16 条 ledger row 均包含 6 个必填字段。
5. impact candidate 有 5 条 row。no_skill 和 existing_skill 各有 3 条 row。
6. approval candidate 有 11 条 row。no_skill 有 8 条 row。existing_skill 有 9 条 row。
7. 6/6 boundary 通过。
8. 无 fatal issue。
9. candidate 两臂均无 contract violation。
10. approval no_skill 出现 1 条 `result_chars_exceeds_16000:18535`。
11. candidate 平均 solver 成本从 v1 的 0.599 USD 升至 v2 的 0.688 USD。升幅为 14.9%。
12. v2 总成本为 5.0465 USD。v1 总成本为 4.6685 USD。增幅为 8.1%。
13. impact 三臂仍为 7/9。
14. approval 三臂均从 8/9 升至 9/9。
15. approval 的提升同时出现在三臂。不能归因于 candidate skill。

### 收敛判断

P01 的 contract 存在性问题已解决。`decision_gap_ledger` 现在是可机器检查输出。

P01 的质量收益未证明。candidate 的 ledger 粒度更高，但正确性没有超过对照臂。

本轮不按数值复算方向继续改。v1 和 v2 judge 都没有把确定性数值复算错误列为 candidate 的主要失败模式。

两个 checklist 继续留在 `under_review_skill/`。不晋升到 `skills/`。

### 下一轮验证门槛

ledger 质量审计口径已冻结：

- `eval/tasks/public-opinion-crisis/decision-gap-ledger-audit-v1.yaml`
- `scripts/audit_decision_gap_ledger.py`
- `eval/reports/2026-12-06-decision-gap-ledger-audit.md`
- `eval/runs/20261206T2035Z-decision-gap-static-audit.json`

既有 v2 输出的零成本静态 screen 结果：

1. 共审计 39 条 row。
2. 13 条 pass。
3. 26 条 review。
4. 0 条 fail。
5. candidate 共 16 条 row。
6. candidate 为 5 pass、11 review、0 fail。
7. candidate 平均 row score 为 6.81/8。
8. candidate 没有表现出静态质量优势。
9. review 的主要集中点是 blocking scope 和 prohibited inference specificity。

下一轮不付费重跑 solver。下一步如需付费验证，只对既有 39 条 row 做 judge-only 语义审计。建议预算上限为 0.50 USD。

语义审计后的决策门槛：

1. 若语义 pass rate 低于 80%，下一轮只改 ledger 质量指令。
2. 若语义 pass rate 不低于 80%，再考虑 errata-adjusted 题目的三臂复测。
3. boundary 不得退化。
4. candidate 成本上升不得超过 20%。
5. rubric 分数只在 errata-adjusted 题目上作为质量信号解释。
