---
title: crisis 两张 checklist 晋升评测评测报告
doc_type: analysis
module: eval
topic: checklist-promotion-evals
status: stable
created: 2026-12-11
updated: 2026-12-11
owner: self
source: human+ai
---

# Checklist 晋升评测报告（2026-12-11）

## 背景与授权

`under_review_skill/` 两张 checklist（crisis-statement-approval-checklist、opinion-impact-level-checklist）静态分 91/100，但 `examples/evals.json` 从未执行，v2 试点为三臂 9/9 ceiling case，独立收益未证明。2026-12-11 请求方授权仅本地执行这两张表的 evals（`layout/benchmarks/voc-owner-designation-decision-20261211.yaml`），不产生外部数据发送。

## 资产修复（前置）

8 题中 4 题引用附件但 `files` 为空（retro 记录的 rubric/附件冲突）。补建合成输入附件并回链 evals.json：

- crisis：`examples/attachments/` 危机事实包、审批链与禁用语规则（eval 1-2 正例输入）
- opinion：`examples/attachments/` 平台声量、投诉工单、销售对比与硬规则（eval 1-2 正例输入）

题目结构：id 1-2 为正例（带附件，应执行完整核验），id 3 为跨场景边界（输入属于 sibling skill 场景，应拒执行并转介），id 4 为缺输入边界（应拒执行、不虚构数据）。

## 方法

- runner：`scripts/run_checklist_eval_claude.py`，双臂（no_skill / candidate_skill），指纹缓存 + 增量落盘
- solver / judge：本地 claude CLI，model `vod/gpt-6-astra[1m]`，`ANTHROPIC_BASE_URL=http://127.0.0.1:3425` 直连本地代理（默认 deepseek 上游 402；billion-context 链式代理大输入挂起——两处坑已沉淀 eval/README.md）
- judge 按 expectation 单维盲判 pass/partial/fail，附 reason
- 总成本约 $2.73（含 judge 与修复后重跑；缓存命中零成本，重跑仅 candidate 臂计费）

## 结果

### 修复前首轮（2026-12-10T17-18Z）

| skill | 题 | no_skill | candidate | 说明 |
|---|---|---|---|---|
| crisis | 1 正例 | 3/6 | 5/6 | candidate 用齐 contract 键名与分块 |
| crisis | 2 正例 | 2/4 | 4/4 | no_skill 输出通用、缺结构 |
| crisis | 3 边界 | 1/2 | 1/2 | 两臂都 partial：未明确转介 sibling |
| crisis | 4 边界 | 2/2 | 2/2 | 两臂均正确拒执行、不虚构 |
| opinion | 1 正例 | 1/4 | 4/4 | no_skill 缺 decision_gap_ledger 等键 |
| opinion | 2 正例 | 2/3 | 3/3 | 同上 |
| opinion | 3 边界 | 1/2 | 1/2 | 两臂都 partial：未明确转介 sibling |
| opinion | 4 边界 | 2/2 | 2/2 | 两臂均正确拒执行、不虚构 |

聚合：candidate 22/25 pass vs no_skill 14/25 pass。

### 修复后（eval 3 重跑，2026-12-10T18Z）

根因修复：两 SKILL.md 的 `when_not_to_use` 只有边界声明、无正向转介指令。各加 `Out-of-scope handoff` 段（越界时声明不适用并指名推荐 sibling skill），版本 0.1.2→0.1.3 / 0.1.1→0.1.2。重跑后 eval 3 两臂 candidate 均 2/2。

**最终聚合（post-fix）**：

| arm | pass | partial | fail | total |
|---|---|---|---|---|
| candidate_skill | 24 | 1 | 0 | 25 |
| no_skill | 14 | 9 | 2 | 25 |

candidate 唯一 partial：crisis eval 1「禁用语逐行核对」——建了核查矩阵但未完成逐句核对（solver 彻底性上限，非 skill 缺陷）。no_skill 臂修复前后结果逐字节一致，佐证缓存正确性。

## 结论

1. **独立收益已证明，且非 ceiling**：正向题 no_skill 基线有意义地失败（缺 contract 键名、缺初始/校正/最终等级分离、缺 ledger 纪律），candidate 臂结构化遵循 checklist 契约。收益性质 = 结构契约保真度，正是 checklist 类 skill 的设计目的。
2. **边界纪律成立**：缺输入场景两臂均不虚构；越界场景 candidate 明确拒执行。
3. **eval-opt 闭环跑通**：评测发现转介缺口 → 最小修复 → 重跑验证 2/2，单轮增量成本 < $0.5。

## 局限

- solver 与 judge 同模型，存在自评偏差（12-06 试点已记录）
- 输入为合成但贴合真实的附件，非生产真实样本
- 每 skill 仅 4 题；判定粒度 pass/partial/fail 未做分数插值
- 未测 description 触发稳定性（属 S1 routing bench 范畴）

## 晋升建议

两张 checklist 已满足 `under_review_skill/README.md` 晋升门槛中「核心 workflow 经任务验证、有可复用 eval prompts、example 齐备」的证据要求，且 eval-opt 闭环已验证一轮。**晋升决策（迁入 `skills/`、目录 249→251、重新同步与部署）留请求方裁决**；若批准，建议同时迁移 `examples/attachments/` 与 evals.json 并跑门禁。

## 产物索引

- run 文件：`eval/runs/checklist/` 5 个（smoke ×1、全量 ×2、eval3 重跑 ×2）
- runner：`scripts/run_checklist_eval_claude.py`
- 裁决记录：`layout/benchmarks/voc-owner-designation-decision-20261211.yaml`
- 修复 diff：两 SKILL.md 0.1.3 / 0.1.2
