---
title: 任务级评测 cache 隔离成本校准补充报告
doc_type: analysis
module: eval
topic: task-eval-cost-calibration
status: stable
created: 2026-12-06
updated: 2026-12-06
owner: self
source: human+ai
---

# 任务级评测 cache 隔离成本校准补充报告

## 结论

1. cache 隔离后，单 tid 三臂 solver 成本为 **2.4296 USD**。
2. 首轮同 tid solver 成本为 **2.4184 USD**。
3. 差异为 **+0.0112 USD**，即 **+0.46%**。
4. cache 隔离后 total token units 为 **221,795**。
5. 首轮同 tid total token units 为 **220,548**。
6. 差异为 **+1,247 units**，即 **+0.57%**。
7. 跨臂 cache 共享不是首轮成本超预估的主要原因。
8. 主要原因仍是 solver 输出冗长、cache 口径和 judge 输入规模。

## 方法

- tid：`7709037414816649002`。
- 输入包：`pilot-20261206`，保持 v0 题目输入。
- run file：`eval/runs/20261206T1900Z-costcal-task-7709037414816649002.json`。
- 执行方式：`--parallel 1 --cache-isolated`。
- 每臂使用独立 nonce：`20261206T1900Z-costcal:<arm>`。
- 不执行 judge。
- 三臂 solver 全部 parse 成功。

## 对照读数

| arm | 首轮成本 USD | 校准成本 USD | 首轮 units | 校准 units | 校准 output tokens |
|---|---:|---:|---:|---:|---:|
| no_skill | 0.802540 | 0.782429 | 66,667 | 65,757 | 24,272 |
| existing_skill | 0.743044 | 0.760058 | 66,508 | 67,543 | 22,958 |
| candidate_skill | 0.872803 | 0.887098 | 87,373 | 88,495 | 25,461 |
| 合计 | 2.418387 | 2.429585 | 220,548 | 221,795 | 72,691 |

## token units 构成

校准轮三臂合计：

| 组成 | units | 占比 |
|---|---:|---:|
| cache creation | 93,509 | 42.2% |
| cache read | 55,577 | 25.1% |
| output | 72,691 | 32.8% |
| 直接 input | 18 | 约 0% |

## 解释

1. 独立 nonce 没有消除 cache read。
2. 剩余 cache read 应主要解释为 Claude CLI 系统前缀、schema 或执行器固定上下文。
3. nonce 只能阻止跨臂复用用户 prompt 中的题目和附件前缀。
4. 首轮三臂并发执行本来就不容易形成跨臂 cache 复用。
5. 因此 cache isolation 的成本差异很小。
6. output tokens 占 32.8%。输出长度是可控制成本杠杆。
7. cache creation 占 42.2%。附件和 skill 输入长度是固定成本杠杆。
8. cache read 占 25.1%。该部分不是题目附件跨臂复用的直接证据。

## 测量 caveat

1. 校准 run 启动时，runner 的 v0 schema 曾短暂使用 enum 形式。
2. 后续已恢复严格 `structured_json_v0` const schema。
3. 该校准 run 三臂实际输出均为 `structured_json_v0`。
4. schema 表述差异很小，不改变主要成本结论。
5. 本校准只覆盖 smoke tid。
6. 本校准不覆盖 judge 成本。
7. 单 tid、单模型、单次采样不能作为统计估计。

## 对预算方法的修正

1. 不再把跨臂 cache 共享作为主要不确定性来源。
2. 单 tid 三臂 solver 成本应按任务复杂度分档。
3. smoke 任务的 cache-isolated 参考值为 **2.43 USD/tid**。
4. 输出长度未受控时，应把 output tokens 视为主要变量。
5. v1 contract 已加入长度约束和必报字段。
6. 下一轮成本校准应使用 v1 contract，并记录 `contract_violations`。

## 证据

- `eval/runs/20261206T1900Z-costcal-task-7709037414816649002.json`
- `eval/runs/20261206T1755Z-smoke-task-7709037414816649002.json`
- `scripts/run_task_eval_claude.py`
- `scripts/summarize_task_eval_runs.py`
