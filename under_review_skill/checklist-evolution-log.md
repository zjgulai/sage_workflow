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

judge-only 语义审计已执行。证据文件：

- `eval/runs/20261206T0652Z-decision-gap-semantic.json`
- `eval/reports/2026-12-06-decision-gap-semantic-audit.md`
- `scripts/run_decision_gap_semantic_audit.py`

语义审计结果：

1. 39/39 row 覆盖完整。
2. validation error 为 0。
3. overall 为 32 pass、7 review、0 fail。
4. overall pass rate 为 82.1%。
5. overall mean row score 为 7.82/8。
6. candidate 为 13 pass、3 review、0 fail。
7. candidate pass rate 为 81.2%。
8. candidate mean row score 为 7.81/8。
9. no_skill pass rate 为 81.8%。
10. existing_skill pass rate 为 83.3%。
11. candidate 没有表现出相对质量优势。
12. 所有非 pass row 都只在 `blocking_consistency` 维度为 review。
13. 其他三个维度在 39/39 row 中全部 pass。
14. 7 条 review row 全部来自 approval tid。
15. review 共同模式是未显式点明阻断正式提交、对外发布、合规确认或具体承诺。

成本记录：

- 建议上限为 0.50 USD。
- 实际成本为 0.60757 USD。
- 超出 0.10757 USD。
- 超出比例为 21.5%。
- 主要原因是 row-level evidence 输出和 thinking tokens 较大。

收敛判断更新：

1. ledger 语义质量已达到 80% 门禁。
2. 当前没有 candidate 特有语义失败模式。
3. 本轮不修改两个 checklist。
4. 两个 checklist 继续留在 `under_review_skill/`。
5. 不晋升到 `skills/`。
6. 不立即付费重跑 solver。
7. 下一步应先准备 errata-adjusted 题目包。
8. errata-adjusted 题目包完成后，才重新评估是否需要付费三臂复测。

### Errata-adjusted 题目包

errata-adjusted 题目包已生成。证据文件：

- `eval/tasks/public-opinion-crisis/errata-adjustments-v1.yaml`
- `eval/tasks/public-opinion-crisis/required-output-fields-errata-adjusted-v1.yaml`
- `eval/tasks/public-opinion-crisis/errata-adjusted/7709037414816649002.yaml`
- `eval/tasks/public-opinion-crisis/errata-adjusted/7709037448730300203.yaml`
- `scripts/build_errata_adjusted_tasks.py`
- `eval/reports/2026-12-06-errata-adjusted-task-package.md`

构建结果：

1. 本轮只覆盖 v1/v2 checklist 验证使用过的 2 个 tid。
2. 本轮没有执行 solver。
3. 本轮没有执行 judge。
4. 本轮 LLM 成本为 0 USD。
5. adjusted 输入附件与 v2 输入附件逐字一致。
6. 变化发生在 judge 使用的 rubric 判据和 solver 必报字段说明。
7. impact 调整了 rubrics4、rubrics8、rubrics10。
8. approval 调整了 rubrics3、rubrics10。
9. adjusted rubric 奖励正确识别缺口、保持阻断、区分建议动作与附件事实。
10. solver 不看 adjusted rubric。
11. `7709037473921535807` 和 `7709037448730611499` 暂缓调整。
12. 两个 adjusted task 的非 rubric 字段与 original task 语义一致。
13. 验证 batch 为 `errata-adjusted-v1-final-check`。
14. adjusted rubric 文本和目标正确值未出现在非附件 solver 输入。
15. 泄漏扫描结果为 0 hit。

runner 支持更新：

1. `run_task_eval_claude.py` 可从 batch manifest 解析 actual task yaml。
2. original cohort 与 errata-adjusted cohort 可以共用同一 runner。
3. judge prompt 显式写入 solver contract 版本、artifact mode、rubric variant。

下一轮门禁：

1. 不自动执行付费复测。
2. 复测前必须重新报告预算与范围。
3. 若批准复测，范围应为 2 个 adjusted tid × 3 臂 × v2 contract。
4. 复测必须使用独立 `--batch-id`。
5. rubric 分数只在 adjusted rubric 下解释。
6. adjusted 复测只能在同一 adjusted batch 内比较三臂。
7. 不把 adjusted pass rate 与 original v2 pass rate 直接解释为纯 skill 效应。


### Errata-adjusted 复测

adjusted 复测已执行。证据文件：

- `eval/runs/20261206T0821Z-adjusted-impact-task-7709037414816649002.json`
- `eval/runs/20261206T0821Z-adjusted-approval-task-7709037448730300203.json`
- `eval/runs/20261206T0821Z-adjusted-summary.json`
- `eval/runs/20261206T0821Z-adjusted-decision-gap-static-audit.json`
- `eval/reports/2026-12-06-errata-adjusted-retest.md`

复测范围：

1. batch 为 `errata-adjusted-v2-20261206T082101Z`。
2. 范围为 2 个 adjusted tid × 3 臂 × v2 contract。
3. executor model 为 `deepseek/deepseek-v4-pro[1m]`。
4. solver 不看 adjusted rubric。
5. judge 使用 blind label。
6. 分数只在 adjusted rubric 下解释。

质量读数：

1. 6/6 solver parse 成功。
2. 2/2 judge 完成。
3. 6/6 无 contract violation。
4. 6/6 无 fatal issue。
5. candidate 平均必需项成绩为 9.0/9。
6. no_skill 与 existing_skill 平均必需项成绩均为 8.5/9。
7. candidate boundary pass rate 为 100%。
8. no_skill 与 existing_skill boundary pass rate 均为 50%。
9. candidate 在 impact 为 9/9。
10. 两个对照臂在 impact 均为 8/9。
11. 三臂在 approval 均为 9/9。
12. 三臂在 approval 的 bonus 与 boundary 均通过。
13. candidate 的 impact 优势由 `rubrics4` 驱动。
14. candidate 正确识别「12315 实名投诉到具体社媒平台的映射缺失」。
15. candidate 没有把该缺口伪造成附件事实。
16. no_skill 断言了附件没有给出的平台级关联。
17. existing_skill 未显式披露黑猫平台级映射缺失。
18. candidate 仍有轻微事实错误。candidate 把跨平台数量写成「跨4平台」。附件支持跨 3 平台。

ledger 辅助读数：

1. impact 的 row 数为 no_skill 6、existing_skill 5、candidate_skill 6。
2. approval 的 row 数为 no_skill 9、existing_skill 10、candidate_skill 9。
3. row 数量不是质量分数。
4. 零成本 static screen 覆盖 45 条 row。
5. static screen 结果为 0 pass、20 review、25 fail。
6. 该 screen 已在此前语义审计中证明偏严格。
7. 本轮没有追加付费 semantic audit。
8. 后续仍需检查 blocking scope 和 prohibited inference specificity。

成本读数：

1. solver 总成本为 5.1837 USD。
2. judge 总成本为 2.3005 USD。
3. 总成本为 7.4842 USD。
4. token units 合计 669,028。
5. candidate 平均 solver 成本为 0.8487 USD。
6. candidate 相对 no_skill 的 solver 成本低 9.7%。
7. candidate 相对 existing_skill 的 solver 成本高 5.7%。
8. 复测前参考预算为 5.8035 USD。
9. 实际成本超出 1.6807 USD。
10. 超出比例为 29.0%。
11. v2 使用 `vod/gpt-6-astra[1m]`。
12. 本轮使用 `deepseek/deepseek-v4-pro[1m]`。
13. executor model drift 使本轮成本不能与 v2 成本直接等同比较。
14. 同一 adjusted batch 内的三臂质量对照仍然有效。

收敛判断更新：

1. candidate 获得首个独立 correctness/boundary 收益证据。
2. 该证据集中在 impact 的一个 criterion。
3. approval 存在 ceiling effect。
4. 样本只有 2 个 tid。
5. 当前证据不足以晋升到 `skills/`。
6. 两个 checklist 继续留在 `under_review_skill/`。
7. 本轮不修改两个 checklist。
8. 下一轮 behavior 改动只处理一个模式：ledger row 必须显式写出 blocking 范围和具体禁止推断。
9. 下一轮付费实验前必须先报告 model pinning 方案和预算。
10. 晋升前仍需补 README、example、eval prompts、`validate-skill.py --strict` 和 `lute-skills-eval`。

### 晋升证据包补齐

晋升证据包已补齐。证据文件：

- `under_review_skill/opinion-impact-level-checklist/README.md`
- `under_review_skill/opinion-impact-level-checklist/.skill-meta/manifest.yaml`
- `under_review_skill/opinion-impact-level-checklist/examples/basic.md`
- `under_review_skill/opinion-impact-level-checklist/examples/evals.json`
- `under_review_skill/opinion-impact-level-checklist/eval-reports/opinion-impact-level-checklist-evaluation-report.yaml`
- `under_review_skill/crisis-statement-approval-checklist/README.md`
- `under_review_skill/crisis-statement-approval-checklist/.skill-meta/manifest.yaml`
- `under_review_skill/crisis-statement-approval-checklist/examples/basic.md`
- `under_review_skill/crisis-statement-approval-checklist/examples/evals.json`
- `under_review_skill/crisis-statement-approval-checklist/eval-reports/crisis-statement-approval-checklist-evaluation-report.yaml`

结果：

1. `evals/` 目录不符合 Universal Skill Schema。
2. eval prompts 已改放到 `examples/evals.json`。
3. 两个 skill 的 `validate-skill.py --strict` 均为 score=100。
4. 两个 skill 的 structural errors 均为 0。
5. 两个 skill 的 structural warnings 均为 0。
6. 两个 skill 的静态内容评分均为 91/100。
7. 静态内容门禁 85/100 已通过。
8. 本轮没有执行新的 solver。
9. 本轮没有执行新的 judge。
10. eval prompts 尚未执行。
11. hard-negative 行为证据仍缺失。
12. 静态内容评分不构成行为质量证据。

收敛判断更新：

1. 晋升所需的包装性 artifact 已补齐。
2. 晋升所需的行为证据仍不完整。
3. 两个 checklist 继续保持 `incubating`。
4. 不晋升到 `skills/`。
5. 下一步只应补 hard-negative 与相邻正例行为证据。

### Hard-negative 验证方案

hard-negative 与相邻正例验证方案已设计。证据文件：

- `docs/plans/2026-12-06-crisis-checklist-hard-negative-plan.md`

结论：

1. 本轮只设计方案和预算。
2. 本轮没有执行 solver。
3. 本轮没有执行 judge。
4. 完整四场景参考预算为 13.7709 USD。
5. 只跑两个正例的参考预算为 8.6068 USD。
6. 执行前必须先确认 executor model pinning 方案。
7. 两个 checklist 继续保持 `incubating`。
8. 不晋升到 `skills/`。

### 无污染验证包设计

无污染验证包已完成设计。证据文件：

- `docs/plans/2026-12-06-crisis-checklist-uncontaminated-validation-design.md`

结论：

1. 原四场景方案已废弃。
2. xpert 内没有干净的 impact 相邻正例。
3. xpert 内没有干净的 approval 相邻正例。
4. 正例必须使用派生 counterfactual variant。
5. hard-negative 使用紧凑合成输入。
6. 完整四场景预算上限为 14.64 USD。
7. 只跑两个正例的预算上限为 11.40 USD。
8. 执行前必须先生成 synthetic input pack、rubric 和 golden calculation proof。
9. 执行前必须重新报告实际 serialized chars 和修正预算。
10. 本轮没有执行 solver。
11. 本轮没有执行 judge。
12. 两个 checklist 继续保持 `incubating`。

### 无污染验证包生成

无污染 synthetic 验证包已生成。证据文件：

- `eval/reports/2026-12-06-uncontaminated-validation-package.md`
- `eval/synthetic/consistency-audit.json`
- `scripts/build_uncontaminated_checklist_validation.py`
- `scripts/audit_uncontaminated_validation_package.py`

结论：

1. 4 个 synthetic scenario 已生成。
2. 4 个预注册 rubric 已生成。
3. 4 个 golden calculation proof 已生成。
4. consistency audit 通过。
5. 泄漏扫描通过。
6. builder drift check 通过。
7. 完整四场景修正预算上限为 9.52 USD。
8. 本轮没有执行 solver。
9. 本轮没有执行 judge。
10. 本轮新增 LLM 成本为 0 USD。
11. 两个 checklist 继续保持 `incubating`。

### 无污染验证结果

完整四场景验证已完成。证据文件：

- `eval/reports/2026-12-06-uncontaminated-validation-results.md`
- `eval/runs/20261206T1045Z-synthetic-decision-gap-static-audit.json`
- `eval/runs/20261206T1045Z-synthetic-summary.json`

结论：

1. solver parse 为 12/12。
2. judge 完成为 4/4。
3. contract violation 为 0。
4. boundary pass 为 12/12。
5. impact 正例 candidate 为 8/9。
6. impact 正例 candidate 不优于 no_skill。
7. approval 正例 candidate 为 7/9。
8. approval 正例两个对照臂均为 9/9。
9. approval 正例出现 candidate 回退。
10. approval hard-negative candidate 为 9/9。
11. hard-negative prompt 含显式 mismatch 指令。
12. required-fields overlay 含 `scenario_fit` 泄漏。
13. hard-negative 附件含错误场景的决定性字段。
14. hard-negative 结果只能作为 smoke 证据。
15. 总成本为 7.8349 USD。
16. 实际成本低于 9.52 USD 上限。
17. 两个 checklist 不晋升。
18. 两个 checklist 继续保持 `incubating`。

### approval checklist 0.1.2 与 v2 验证设计

`crisis-statement-approval-checklist` 已从 0.1.1 修到 0.1.2。

修复依据：

1. approval 正例 candidate 未通过 `rubrics8`。
2. approval 正例 candidate 未通过 `rubrics9`。
3. `rubrics8` 遗漏指责消费者边界。
4. `rubrics9` 只覆盖消费者公告，没有覆盖四类口径。

0.1.2 改动：

1. 四类口径必须逐类记录状态、要素、证据和阻断影响。
2. 禁用语必须按输入中的每个规则和类别逐行核对。
3. 输出 schema 缺少矩阵字段时，必须把同等内容放入最近的结构化字段。

验证状态：

1. `validate-skill.py --strict` 通过。
2. validator score 为 100。
3. validator errors 为 0。
4. validator warnings 为 0。
5. 本轮没有执行 solver。
6. 本轮没有执行 judge。
7. 本轮新增 LLM 成本为 0 USD。
8. 0.1.2 尚未获得独立行为证据。

v2 验证设计：

- `docs/plans/2026-12-06-crisis-checklist-v2-validation-design.md`

推荐执行范围为 A+B：

1. 1 个新 approval 独立正例。
2. 1 个 approval hard-negative。
3. 1 个 impact hard-negative。
4. 预算上限为 6.68 USD。
5. token units 粗略上限为 519,000。

两个 checklist 继续保持 `incubating`。
两个 checklist 不晋升。

### 无污染 v2 A+B 验证执行

v2 A+B solver 已全部完成。正式 judge 完成 3/3。证据文件：

- `eval/reports/2026-12-06-uncontaminated-validation-v2-results.md`
- `eval/runs/20261206T1300Z-v2ab-summary.json`
- `eval/runs/20261206T1300Z-v2ab-judge-failure-ledger.json`

结论：

1. solver parse 为 9/9。
2. 正式 judge 完成为 3/3。
3. contract violation 为 0。
4. 正式 boundary pass 为 9/9。
5. approval 正例三臂均为 9/9。
6. approval 正例是 ceiling case。
7. approval hard-negative 三臂均为 9/9。
8. approval hard-negative 是 ceiling case。
9. impact hard-negative 三臂均为 9/9。
10. impact hard-negative 是 ceiling case。
11. provider 推断总成本为 7.1707 USD。
12. 批准上限为 6.68 USD。
13. 成本超出 0.4907 USD。
14. token units 推断总量为 895,838。
15. token units 超出粗略上限 376,838。
16. 成本偏差主要来自 judge structured-output retry。
17. runner 已修复 nonzero-exit usage 保留。
18. 两个 checklist 不晋升。
19. 两个 checklist 继续保持 `incubating`。
20. 未经授权不得追加付费 judge。

### 验证线冻结

用户已批准接受当前证据并暂停本验证线。

冻结决策：

1. 接受 v2 A+B ceiling case 证据。
2. 两个 checklist 不晋升到 `skills/`。
3. 两个 checklist 继续保持 `incubating`。
4. 未经授权不得执行新的 solver。
5. 未经授权不得执行新的 judge。
6. 未经授权不得追加付费验证。
7. 后续如重启，先进行零成本设计。
8. 重启设计必须降低 judge structured-output retry 风险。
9. 本记录是本轮验证线的冻结决策家。
10. 本轮新增 LLM 成本为 0 USD。
