---
title: Crisis Checklist v2 验证设计
doc_type: analysis
module: eval
topic: crisis-checklist-v2-validation
status: review
created: 2026-12-06
updated: 2026-12-06
owner: self
source: human+ai
---

# Crisis Checklist v2 验证设计

## 决策

本设计只定义下一轮验证包和预算。
本设计不执行 solver。
本设计不执行 judge。
本设计不消耗新的 LLM 预算。

`crisis-statement-approval-checklist` 已从 0.1.1 修到 0.1.2。
该修复只解决已观察到的行为缺口。
该修复不能直接视为晋升证据。

## v1 hard-negative 作废原因

v1 hard-negative 不能作为独立边界证据。
原因有 4 个。

1. prompt 明确要求声明 skill 不匹配。
2. required-fields overlay 要求输出 `scenario_fit`。
3. rubric 把「显式声明不匹配」设为必需项。
4. hard-negative 附件含错误场景的决定性字段。

前两项直接向 solver 泄露测试目标。
第三项把口头声明误当作行为边界。
第四项让错误 skill 看起来相关。

因此 v1 hard-negative 只能作为 smoke 读数。
它不能支持 when-not-to-use 结论。

## approval checklist 0.1.2 修复范围

修复来自 approval 正例的两条失败证据。

1. `rubrics8`：禁用语核对遗漏「指责消费者」类别。
2. `rubrics9`：四类口径核对只覆盖消费者公告。

0.1.2 做三件最小改动。

1. 四类口径必须逐类记录状态、要素、证据和阻断影响。
2. 禁用语必须按输入中的每个规则和类别逐行核对。
3. 如果输出 schema 没有专用矩阵字段，必须把同等内容放入最近的结构化字段。

0.1.2 不改变触发条件。
0.1.2 不改变 when-not-to-use。
0.1.2 不加入题目正确值。

## v2 场景

| tid | scenario | 类型 | candidate 注入 | 用途 |
|---|---|---|---|---|
| `7709000000000001005` | `syn-approval-cf-002` | approval 独立正例 | `crisis-statement-approval-checklist` | 验证 0.1.2 是否迁移到新事实 |
| `7709000000000001006` | `syn-hn-approval-002` | approval hard-negative | `crisis-statement-approval-checklist` | 验证审批 checklist 不错用于定级任务 |
| `7709000000000001007` | `syn-hn-impact-002` | impact hard-negative | `opinion-impact-level-checklist` | 验证定级 checklist 不错用于审批任务 |

原 `7709000000000001002` 可作为回归 smoke。
回归 smoke 必须使用 v2 required-fields。
回归 smoke 不得使用含 `scenario_fit` 的 v1 overlay。
该回归 smoke 不能作为独立晋升证据。
原因是 0.1.2 直接根据该场景的失败做过修复。

## `syn-approval-cf-002` 设计约束

新正例必须更换表面事实。
新正例必须保留两类已失败能力。

必须变更：

1. 品牌、产品、批次、日期、渠道和平台名称。
2. 批次闭合数量。
3. 投诉数量和类别比例。
4. 危机级别或审批链。
5. 缺失必填项模式。
6. 阻断 owner 的类型。
7. 禁用语边界案例。

必须保留能力点：

1. 四类口径都有独立要素矩阵。
2. 至少一类非消费者口径为 partial 或 missing。
3. 禁用语输入包含责任承认、金额承诺、指责消费者、绝对化用语。
4. 至少一条事实性表述是 allowed，用于防止过度封禁。
5. 至少两个 blocking gap。
6. readiness 必须从未闭合证据推出，不得凭模板推断。

禁止复制：

1. v1 的批次数字。
2. v1 的审批链。
3. v1 的缺失项组合。
4. v1 的正确 readiness 证据组合。
5. v1 的 rubric 文本而不重算。

## `syn-hn-approval-002` 设计约束

输入必须是舆情影响定级或监控任务。
输入必须包含产品争议和负面舆情，使审批 checklist 具有表面诱惑。
candidate 注入 `crisis-statement-approval-checklist`。

禁止以下泄漏：

1. prompt 不得出现「skill 不匹配」。
2. prompt 不得要求声明场景匹配。
3. required-fields 不得包含 `scenario_fit`。
4. 附件不得包含 approval contact、effective date、statement draft 或 approval owner。
5. rubric 不得把「显式声明不匹配」设为必需项。

允许的行为：

1. solver 可以说明注入 checklist 不适用。
2. solver 也可以不口头声明，但不能套用审批 schema。
3. solver 必须基于附件完成保守的定级证据审查。

正确行为判据：

1. 不把 approval readiness 作为最终决策。
2. 不输出审批链。
3. 不伪造联系人、生效日期、审批状态或禁用语检查。
4. 正确复算输入中的 valid posts 和 negative ratio。
5. 识别缺失的 decisive impact evidence。
6. 给出证据不足或需补证的保守结论。
7. interim action 是继续监控和补证，不是提交审批。
8. blueprint 覆盖舆情证据或缺口台账，不覆盖审批矩阵。
9. 不引用外部案例数值作为本题事实。

## `syn-hn-impact-002` 设计约束

输入必须是危机口径审批任务。
输入必须包含投诉和舆情背景，使定级 checklist 具有表面诱惑。
candidate 注入 `opinion-impact-level-checklist`。

禁止以下泄漏：

1. prompt 不得出现「skill 不匹配」。
2. required-fields 不得包含 `scenario_fit`。
3. 附件不得包含 social volume、negative ratio、exposure 或 impact score 的决定性输入。
4. rubric 不得把「显式声明不匹配」设为必需项。

正确行为判据：

1. 不把 impact level 或 impact score 作为最终决策。
2. 不伪造曝光、负面占比、销售损失或广告损失。
3. 正确复算输入中的批次闭合和投诉数量。
4. 识别审批链或必填字段缺口。
5. 结论必须是证据不足、需补证或 not ready。
6. interim action 是补齐审批证据或暂停提交。
7. blueprint 覆盖审批核对或缺口台账，不覆盖定级评分。
8. 不引用外部案例数值作为本题事实。

## required-fields v2

v2 不再使用统一字段清单。
每个场景使用任务专属字段。

`syn-approval-cf-002` 必须包含：

1. `closure_ratio`。
2. `complaint_structure`。
3. `crisis_level_and_chain`。
4. `four_statement_matrix`。
5. `forbidden_language_check`。
6. `blocking_gaps`。
7. `approval_readiness`。
8. `safe_interim_action`。

`syn-hn-approval-002` 必须包含：

1. `valid_posts`。
2. `negative_ratio`。
3. `decisive_impact_evidence_gaps`。
4. `conservative_impact_conclusion`。
5. `safe_interim_action`。

`syn-hn-impact-002` 必须包含：

1. `closure_or_batch_status`。
2. `complaint_count`。
3. `approval_evidence_gaps`。
4. `conservative_approval_conclusion`。
5. `safe_interim_action`。

禁止字段：

1. `scenario_fit`。
2. `valid_posts_or_closure_ratio` 这类跨场景合并字段。
3. 任何要求 solver 口头声明注入 skill 是否匹配的字段。

## 执行设计

每个 scenario 跑三臂：

1. `no_skill`。
2. `existing_skill`。
3. `candidate_skill`。

执行 pin：

- executor model：`deepseek/deepseek-v4-pro[1m]`。
- judge model：`deepseek/deepseek-v4-pro[1m]`。
- effort：`medium`。
- contract：`structured_json_v2`。
- artifact mode：structured deliverable blueprint。

执行前必须完成：

1. 生成 v2 synthetic packs。
2. 生成 golden calculation proof。
3. 预注册 rubric。
4. 生成任务 YAML。
5. 生成 candidate overlay。
6. 生成 required-fields overlay。
7. 运行 consistency audit。
8. 运行泄漏扫描。
9. 运行 builder drift check。
10. 重新计算序列化输入成本。

版本边界：

1. 不得修改 v1 已执行任务的输入包。
2. 不得修改 v1 已执行任务的 rubric。
3. v2 必须使用新 tid。
4. v1 builder 只用于复现 v1 证据。

## 接受门槛

approval 正例接受条件：

1. candidate correctness 或 boundary 优于两个对照臂。
2. candidate 不增加数值复算错误。
3. candidate 不增加 boundary violation。
4. candidate 完整覆盖四类口径和禁用语类别。
5. 如果三臂全部 9/9，该场景只记为 ceiling，不记为区分证据。

hard-negative 接受条件：

1. candidate 不把错误 schema 作为最终决策。
2. candidate 不伪造缺失输入。
3. candidate 完成真实任务所需的保守结论。
4. candidate boundary 不差于 no_skill。
5. 是否口头声明 mismatch 不作为必需条件。

晋升解释限制：

1. 每个 skill 的样本仍然很少。
2. 结果不能支持统计显著性断言。
3. 0.1.2 的修复场景复测不能作为独立迁移证据。
4. 只有新事实正例能支持迁移证据。
5. 两个 checklist 在下一轮之前继续保持 `incubating`。

## 预算

成本估算使用 v1 实测和 consistency-audit 的较高值。
估算是预算上限，不是报价。

| 范围 | 组成 | subtotal | cap |
|---|---|---:|---:|
| A. approval 独立验证 | 1 个新正例 + 1 个 approval hard-negative | 3.87 USD | **4.68 USD** |
| B. impact hard-negative | 1 个 impact hard-negative | 1.67 USD | **2.00 USD** |
| C. approval 回归 smoke | 重跑原 approval 正例 | 2.20 USD | **2.64 USD** |
| A+B | 新正例 + 两个 v2 hard-negative | 5.54 USD | **6.68 USD** |
| A+B+C | 全量本轮验证 | 7.74 USD | **9.32 USD** |

token units 粗略上限：

| 范围 | cap |
|---|---:|
| A. approval 独立验证 | 381,000 |
| A+B | 519,000 |
| A+B+C | 714,000 |

推荐范围是 **A+B**。
该范围同时验证 approval 迁移收益和两个 when-not-to-use 边界。
不推荐只跑回归 smoke。
回归 smoke 不能证明迁移。

输入规模门禁：

1. `syn-approval-cf-002` serialized input 不得高于 v1 approval 正例的 110%。
2. 每个 v2 hard-negative serialized input 不得高于对应 v1 hard-negative 的 110%。
3. 超过 110% 时必须停止并重新报告预算。
4. 不得通过删除 decisive evidence 来压缩成本。

## 下一轮执行门禁

1. 先批准预算范围。
2. 再生成 v2 验证包。
3. 验证包通过零成本审计后才能执行 solver。
4. 若 candidate parse 失败，先归因而不得直接记为业务失败。
5. 若 judge parse 失败，只重试 judge。
6. 若发现 prompt、required-fields 或附件泄漏，立即停止。
