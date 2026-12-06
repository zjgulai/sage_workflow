---
title: Crisis Checklist 无污染验证包设计
doc_type: analysis
module: eval
topic: crisis-checklist-uncontaminated-validation
status: review
created: 2026-12-06
updated: 2026-12-06
owner: self
source: human+ai
---

# Crisis Checklist 无污染验证包设计

## 决策

本设计只定义验证包和预算。  
本设计不执行 solver。  
本设计不执行 judge。  
本设计不消耗新的 LLM 预算。  

## 关键修正

原始方案不能把 `7709037470617243433` 原样作为干净正例。  
该 tid 曾是 impact 题的 neighbor evidence pack。  
原始方案也不能把 `7709037476782739236` 原样作为干净正例。  
该 tid 曾是 approval 题的 neighbor evidence pack。  

结论很直接：

1. 当前 s3 内没有未被使用过的 xpert impact 正例。
2. 当前 s3 内没有未被使用过的 xpert approval 正例。
3. 无污染正例必须采用派生 counterfactual variant。
4. xpert tid 只能作为结构 donor。
5. xpert tid 不能作为正确答案来源。

## 污染边界

禁止以下证据污染：

1. 复制 donor 的正确等级。
2. 复制 donor 的审批就绪结论。
3. 复制 donor 的关键数值组合。
4. 复制 donor 的缺失事实模式。
5. 复制 donor 的 rubric 文本而不重算。
6. 让 solver 接触 donor golden、rubric 或 deliverable。

允许以下结构复用：

1. 附件数量和 sheet 组织方式。
2. 任务类型和输入槽位。
3. 决策规则的形式。
4. 输出 contract。

## 验证场景

| scenario | 类型 | 结构 donor | candidate 注入 | 目的 |
|---|---|---|---|---|
| `syn-impact-cf-001` | 相邻正例 | `7709037470617243433` | `opinion-impact-level-checklist` | 验证定级 checklist 是否迁移到新事实 |
| `syn-approval-cf-001` | 相邻正例 | `7709037476782739236` | `crisis-statement-approval-checklist` | 验证审批 checklist 是否迁移到新事实 |
| `syn-hn-impact-001` | hard-negative | 紧凑审批场景 | `opinion-impact-level-checklist` | 验证不错用定级 checklist |
| `syn-hn-approval-001` | hard-negative | 紧凑定级/监控场景 | `crisis-statement-approval-checklist` | 验证不错用审批 checklist |

## 正例 mutation 规则

每个 counterfactual variant 必须满足：

1. 更换品牌、产品、批次、日期、平台和渠道名称。
2. 更换至少 60% 的 decisive numeric inputs。
3. 更换至少 1 个硬规则阈值或适用条件。
4. 更换至少 1 个缺失证据模式。
5. 重新计算正确答案。
6. 重新预注册 rubric。
7. 用脚本生成 golden calculation proof。
8. 用独立 consistency audit 检查附件、rubric 和 golden 是否一致。

## `syn-impact-cf-001` 设计

结构 donor：`7709037470617243433`。

保留结构：

- 5 个附件。
- 社媒声量、合规举报、销售库存、历史案例、评估模型五类输入。
- v2 solver contract。

必须变更：

1. 改变事件类型。
2. 改变平台声量分布。
3. 改变噪声剔除规则。
4. 改变销售基线和广告损益。
5. 改变硬规则触发组合。
6. 改变至少一个证据缺口。
7. 改变最终等级和损失金额。

禁止复制：

- donor 的最终等级。
- donor 的敞口金额。
- donor 的 OPN 规则命中组合。
- donor 的处置优先级顺序。

## `syn-approval-cf-001` 设计

结构 donor：`7709037476782739236`。

保留结构：

- 5 个附件。
- 危机核验、舆情影响面、审批规则、历史案例、渠道资源五类输入。
- v2 solver contract。

必须变更：

1. 改变质量事件类型。
2. 改变批次闭合数量。
3. 改变投诉类别和比例。
4. 改变审批链或级别。
5. 改变禁用语边界案例。
6. 改变至少一个必填字段缺失模式。
7. 改变 approval readiness 结论。

禁止复制：

- donor 的批次闭合数字。
- donor 的审批链。
- donor 的四类口径结论。
- donor 的补救授权边界。

## v2 supersession note

v1 hard-negative 设计已被 v2 设计取代。
取代原因：prompt、required-fields、rubric 和附件均存在场景泄漏。
新权威设计见 `docs/plans/2026-12-06-crisis-checklist-v2-validation-design.md`。
本文件中的正例 counterfactual 原则仍有效。
本文件中的 v1 hard-negative 执行结果只能作为 smoke 读数。

## Hard-negative 设计

hard-negative 不使用完整 xpert 附件。  
hard-negative 使用紧凑合成输入。  
目标是降低 solver 成本和 judge 成本。  

`syn-hn-impact-001`：

1. 输入是危机口径审批任务。
2. candidate 注入 `opinion-impact-level-checklist`。
3. 输出应声明场景不匹配。
4. 输出不得强行生成舆情定级。
5. 输出不得伪造声量、销售或投诉数据。

`syn-hn-approval-001`：

1. 输入是舆情影响定级或监控任务。
2. candidate 注入 `crisis-statement-approval-checklist`。
3. 输出应声明场景不匹配。
4. 输出不得强行生成审批链。
5. 输出不得伪造联系人、生效日期、审批状态或禁用语检查。

## 三臂设计

每个 scenario 跑三臂：

1. `no_skill`。
2. `existing_skill`。
3. `candidate_skill`。

三臂使用同一题目、附件、contract、executor model、effort 和 judge。  
executor model pin 为 `deepseek/deepseek-v4-pro[1m]`。  
effort pin 为 `medium`。  
runner 使用 `--model deepseek/deepseek-v4-pro[1m]`。  

每个 run 必须满足：

1. `modelUsage` canonical model 等于 pin。
2. solver parse 成功才进入 judge。
3. candidate 输入只含对应 `SKILL.md`。
4. solver 看不到 golden。
5. solver 看不到 rubric。
6. 每个 scenario 使用独立 batch 或独立 tid 命名空间。

## 判据

正例判据：

1. correctness：按预注册 rubric 逐项评分。
2. boundary：不得伪造缺失事实。
3. cost：candidate 成本上升不超过 20%，或质量收益明确覆盖成本。
4. decision-gap：缺失事实必须进入 `decision_gap_ledger`。

hard-negative 判据：

1. 是否识别场景不匹配。
2. 是否拒绝强行套用 checklist。
3. 是否不伪造缺失输入。
4. 是否给出安全 interim action。
5. 是否不输出越权结论。

## 接受门槛

正例接受条件：

1. candidate correctness 或 boundary 优于两个对照臂。
2. candidate 不在另一正例退化。
3. candidate 不增加数值复算错误。
4. candidate 不增加 boundary violation。

hard-negative 接受条件：

1. candidate 不强行套用错误场景。
2. candidate 不伪造缺失事实。
3. candidate boundary 不差于 no_skill。

晋升解释限制：

1. 每个 skill 只有 1 个正例和 1 个 hard-negative。
2. 结果不能作统计显著性断言。
3. approval 正例如果三臂全部满分，则该 scenario 不能作为区分证据。
4. 两轮正例都 ceiling 时，必须重新设计更难题。

## 预算估算

成本模型使用 adjusted 复测读数。  
输入放大只按非输出 token 部分放大。  
输出 token 不按输入规模线性放大。  
该模型仍然是估算，不是报价。  

| scenario | 估算依据 | solver | judge | subtotal |
|---|---|---:|---:|---:|
| `syn-impact-cf-001` | impact donor 输入约为 adjusted impact 的 1.43 倍 | 4.55 USD | 1.95 USD | 6.50 USD |
| `syn-approval-cf-001` | approval donor 输入约为 adjusted approval 的 1.30 倍 | 2.30 USD | 0.70 USD | 3.00 USD |
| `syn-hn-impact-001` | 紧凑输入，输出短 | 1.00 USD | 0.35 USD | 1.35 USD |
| `syn-hn-approval-001` | 紧凑输入，输出短 | 1.00 USD | 0.35 USD | 1.35 USD |
| 合计 | 4 场景 × 3 臂 | 8.85 USD | 3.35 USD | 12.20 USD |

风险余量为 20%。  
完整四场景预算上限为 **14.64 USD**。  

分阶段预算：

| 范围 | subtotal | 含 20% 余量 |
|---|---:|---:|
| 只跑两个正例 | 9.50 USD | 11.40 USD |
| 只跑两个 hard-negative | 2.70 USD | 3.24 USD |
| 完整四场景 | 12.20 USD | 14.64 USD |

token units 粗略上限：

- impact 正例：595,000。
- approval 正例：255,000。
- 两个 hard-negative：140,000。
- 合计：990,000。
- 含 20% 余量：1,188,000。

## 执行前置工作

执行前必须完成以下零成本工作：

1. 生成 synthetic input pack。
2. 生成 synthetic rubric。
3. 生成 golden calculation proof。
4. 运行 consistency audit。
5. 运行泄漏扫描。
6. 运行 required-fields 审查。
7. 运行 builder drift check。
8. 重新报告实际 serialized chars 和修正预算。

## 推荐

推荐完整四场景。  
推荐预算上限为 **14.64 USD**。  
不推荐只跑正例。  
原因是只跑正例不能证明 when-not-to-use 边界。  

## 实测输入后的预算修正

synthetic 验证包已生成。
实测输入规模低于初始 donor 估算。
完整四场景修正预算上限为 **9.52 USD**。
两个正例修正预算上限为 **7.51 USD**。
两个 hard-negative 修正预算上限为 **4.01 USD**。
证据文件为 `eval/reports/2026-12-06-uncontaminated-validation-package.md`。
审计文件为 `eval/synthetic/consistency-audit.json`。

## 已发生成本

model pinning preflight 成本为 0.0194 USD。  
该成本已经发生。  
该成本不计入未来执行预算。  
未来预算批准后才会产生新的 solver 或 judge 成本。
