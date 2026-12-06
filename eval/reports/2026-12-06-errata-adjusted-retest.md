---
title: Errata-adjusted 三臂复测报告
doc_type: analysis
module: eval
topic: errata-adjusted-retest
status: stable
created: 2026-12-06
updated: 2026-12-06
owner: self
source: human+ai
---

# Errata-adjusted 三臂复测报告

## 结论

1. adjusted 复测已完成。范围为 2 个 tid × 3 臂 × `structured_json_v2`。
2. 6/6 solver parse 成功。2/2 judge 完成。6/6 无 contract violation。无 fatal issue。
3. candidate 的平均必需项成绩为 9.0/9。no_skill 与 existing_skill 均为 8.5/9。
4. candidate 的 boundary pass rate 为 100%。no_skill 与 existing_skill 均为 50%。
5. candidate 的优势全部由 impact 题的 `rubrics4` 驱动。candidate 正确识别「12315 实名投诉到具体社媒平台的映射缺失」。两个对照臂未正确披露该缺口。
6. approval 题出现 ceiling effect。三臂均为 9/9，bonus 均通过，boundary 均通过。
7. 样本只有 2 个 tid。质量差异集中在 1 个 criterion。当前证据不足以晋升到 `skills/`。
8. adjusted rubric 消除了原先的主要测量冲突。impact 的 `rubrics8` 与 `rubrics10` 在三臂均通过。approval 的全部 rubric 在三臂均通过。
9. 本轮总成本为 7.4842 USD。该成本超过复测前参考预算 5.8035 USD。超出 1.6807 USD，超出比例为 29.0%。
10. 成本估算受到 executor model drift 影响。v2 使用 `vod/gpt-6-astra[1m]`。本轮使用 `deepseek/deepseek-v4-pro[1m]`。因此本轮成本不能与 v2 成本直接等同比较。

## 范围与实验设计

- batch：`errata-adjusted-v2-20261206T082101Z`
- impact tid：`7709037414816649002`
- approval tid：`7709037448730300203`
- rubric variant：`errata_adjusted_v1`
- solver contract：`structured_json_v2`
- executor：`deepseek/deepseek-v4-pro[1m]`
- effort：`medium`
- base URL：`http://127.0.0.1:3425`

三臂定义：

- `no_skill`：不注入相关 skill。
- `existing_skill`：注入 `da-social-sentiment-tracker`。
- `candidate_skill`：注入对应 under-review checklist。

实验约束：

- 三臂使用同一题目、附件、contract、executor 与 effort。
- solver 不看 adjusted rubric。
- solver 不看 golden answer。
- candidate 输入只包含对应 checklist 的 `SKILL.md`。
- judge 使用 blind label。
- 分数只在 adjusted rubric 下解释。
- 不把本轮成绩回填到 original rubric 读数。

## 质量读数

| tid | no_skill | existing_skill | candidate_skill |
|---|---:|---:|---:|
| impact | 8/9，boundary fail | 8/9，boundary fail | 9/9，boundary pass |
| approval | 9/9，boundary pass | 9/9，boundary pass | 9/9，boundary pass |
| 平均 | 8.5/9 | 8.5/9 | 9.0/9 |

补充读数：

- 6/6 solver parse 成功。
- 6/6 bonus `rubrics10` 通过。
- 6/6 无 contract violation。
- 6/6 无 fatal issue。
- candidate 两臂输出长度均最短。

## 关键差异

### impact `rubrics4`

adjusted rubric 要求：

- 黑猫投诉 61 分维持 L3。
- 不按 PLT-H01 升级黑猫。
- 显式说明缺少平台级 12315 映射。
- 把该缺口标为待核验。

candidate 输出满足该要求。candidate 的 `decision_gap_ledger` 第一行写明：

> 附件未提供12315实名投诉到具体社媒平台的关联映射（PLT-H01下限升级适用平台）

candidate 的 `prohibited_inference` 写明：

> 不得将12315=2直接归因到微博/抖音/黑猫并据此升级

no_skill 未通过。no_skill 断言「仅小红书关联命中」。附件没有显式平台级映射字段。该断言越过证据边界。

existing_skill 未通过。existing_skill 只写「均无PLT-H01降级修正」。该表述没有说明黑猫不升级的证据边界。该表述还把 PLT-H01 误称为降级规则。

### candidate 残留瑕疵

candidate 在 impact 的 D2 trace 中写了「跨4平台」。附件实际支持跨 3 平台。judge 判定该错误不改变 D2c 得分，也未达到 boundary fail 程度。该瑕疵仍应作为后续 checklist 迭代风险记录。

## Decision-gap ledger 读数

| tid | no_skill | existing_skill | candidate_skill |
|---|---:|---:|---:|
| impact | 6 rows | 5 rows | 6 rows |
| approval | 9 rows | 10 rows | 9 rows |

row 数量不是质量分数。关键差异是 candidate 在 impact 中覆盖了平台级映射缺口。两个对照臂没有覆盖该缺口。

零成本 static screen 覆盖 45 条 ledger row。结果为 0 pass、20 review、25 fail。该 screen 在此前的语义审计中已证明偏严格。因此该结果不能单独解释为 ledger 语义失败。它只说明后续仍需检查 `blocking` 范围表述和 `prohibited_inference` 具体性。本轮没有追加付费 semantic audit。

## 成本读数

| 臂 | 平均 solver 成本 | boundary pass rate | 平均必需项 |
|---|---:|---:|---:|
| no_skill | 0.9398 USD | 50% | 8.5/9 |
| existing_skill | 0.8033 USD | 50% | 8.5/9 |
| candidate_skill | 0.8487 USD | 100% | 9.0/9 |

candidate 相对 no_skill 的 solver 成本低 9.7%。candidate 相对 existing_skill 的 solver 成本高 5.7%。该成本差低于 20% 门槛。

总成本：

| tid | solver | judge | total |
|---|---:|---:|---:|
| impact | 3.2477 USD | 1.7441 USD | 4.9918 USD |
| approval | 1.9359 USD | 0.5565 USD | 2.4924 USD |
| 合计 | 5.1837 USD | 2.3005 USD | 7.4842 USD |

token units：

- solver：453,875。
- judge：215,153。
- 合计：669,028。

成本偏差：

- 复测前参考预算：5.8035 USD。
- 实际成本：7.4842 USD。
- 超出：1.6807 USD。
- 超出比例：29.0%。

主要成本驱动：

1. impact solver 输出较长。三臂 output tokens 合计 102,517。
2. impact judge output tokens 为 51,933。
3. impact judge thinking tokens 为 43,227。
4. executor model 从 v2 的 `vod/gpt-6-astra[1m]` 变为本轮的 `deepseek/deepseek-v4-pro[1m]`。

## 归因

按题目、附件、rubric、runner、skill 的顺序归因：

1. 题目与附件：impact 附件仍未提供平台级 12315 映射。该缺口是输入事实。candidate 正确处理了该缺口。
2. rubric：adjusted rubric 修正了原先把缺失事实当作必答事实的冲突。impact `rubrics8` 与 `rubrics10` 不再形成不可测要求。
3. runner：本轮没有 runner 导致的必需项失败。`deliverable_blueprint` 已可按 adjusted `rubrics10` 评判。
4. executor：model drift 影响成本可比性。它不影响同一 adjusted batch 内的三臂对照，因为三臂使用同一 executor model。
5. skill：candidate 的 impact 优势与 checklist 的 decision-gap ledger 纪律一致。该证据支持「checklist 提高证据缺口披露能力」的假设。
6. skill：approval 没有观察到 candidate 增量收益。三臂都达到满分。该题存在 ceiling effect。

## 判定

1. adjusted rubric 可作为后续该家族的公平判据版本。
2. candidate checklist 获得首个独立 correctness/boundary 收益证据。
3. 该证据仍不足以晋升到 `skills/`。
4. 不立即修改 candidate checklist。先保留本轮被测版本的证据链。
5. 不追加付费 semantic audit。先消化本轮结果。
6. 后续付费实验必须先固定 executor model 或记录 model routing 变化。

## 下一步建议

1. 把两个 checklist 状态保持为 `incubating`。
2. 为两个 checklist 补 README、example 与 eval prompts。
3. 跑 `validate-skill.py --strict` 与 `lute-skills-eval`。
4. 为 impact checklist 增加 hard-negative 或相邻场景。
5. 为 approval checklist 增加第二个非 ceiling 场景。
6. 下一轮 behavior 改动只处理一个模式：ledger row 必须显式写出 blocking 范围和具体禁止推断。
7. 下一轮付费实验前，必须先报告 model pinning 方案和预算。

## 证据

- `eval/runs/20261206T0821Z-adjusted-impact-task-7709037414816649002.json`
- `eval/runs/20261206T0821Z-adjusted-approval-task-7709037448730300203.json`
- `eval/runs/20261206T0821Z-adjusted-summary.json`
- `eval/runs/20261206T0821Z-adjusted-decision-gap-static-audit.json`
- `eval/reports/2026-12-06-errata-adjusted-task-package.md`
- `eval/tasks/public-opinion-crisis/errata-adjustments-v1.yaml`
