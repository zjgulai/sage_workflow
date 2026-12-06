---
title: v2 Decision-Gap Contract 验证报告
doc_type: analysis
module: eval
topic: v2-decision-gap-validation
status: stable
created: 2026-12-06
updated: 2026-12-06
owner: self
source: human+ai
---

# v2 Decision-Gap Contract 验证报告

## 结论

1. `structured_json_v2` 可运行。6/6 solver parse 成功。2/2 judge 完成。
2. `decision_gap_ledger` 的 contract compliance 目标达成。candidate 两臂均输出合法 ledger。
3. candidate 的 16 条 ledger row 均包含 6 个必填字段。
4. boundary 没有退化。6/6 boundary 通过。无 fatal issue。
5. candidate 没有表现出独立正确性收益。三臂平均分相同。
6. approval 的必需项分数从 8/9 升至 9/9。该提升同时出现在三臂。不能归因于 candidate skill。
7. candidate 成本仍在接受区间。candidate 平均 solver 成本从 v1 的 0.599 USD 升至 v2 的 0.688 USD。升幅为 14.9%。
8. 当前证据仍不足以把两个 checklist 晋升到 `skills/`。

## 范围

- `7709037414816649002`：舆情影响定级 smoke。
- `7709037448730300203`：危机口径审批。
- candidate：`under_review_skill/opinion-impact-level-checklist` 或 `under_review_skill/crisis-statement-approval-checklist`。
- contract：`structured_json_v2`。
- 验证目标：contract compliance、decision-gap 覆盖率、boundary、成本。

## 质量读数

| tid | 版本 | no_skill | existing_skill | candidate_skill | 共同失败 |
|---|---|---:|---:|---:|---|
| impact smoke | v1 | 7/9 | 7/9 | 7/9 | r4/r8/r10 |
| impact smoke | v2 | 7/9 | 7/9 | 7/9 | r4/r8/r10 |
| approval | v1 | 8/9 | 8/9 | 8/9 | r3/r10 |
| approval | v2 | 9/9 | 9/9 | 9/9 | r10* |

`r10*` 是 bonus 项失败。approval 的 9 个必需项全部通过。

## Decision-gap 读数

| tid | no_skill | existing_skill | candidate_skill |
|---|---:|---:|---:|
| impact smoke | 3 rows | 3 rows | 5 rows |
| approval | 8 rows | 9 rows | 11 rows |

candidate 的 ledger row 更细。row 数量不是质量分数。它只表示缺口被拆分的粒度。

candidate row 示例覆盖以下决策阻塞：

- 黑猫与实名投诉的平台关联证据。
- 业务恢复 KPI 与验收期限。
- 正式联系方式与生效日期。
- 审批节点人员、时间和签批状态。
- 跨平台 48 小时发布资源。
- 换货库存与跨境履约安排。

## 成本读数

| 臂 | v1 平均 solver 成本 | v2 平均 solver 成本 | 变化 |
|---|---:|---:|---:|
| no_skill | 0.633 USD | 0.718 USD | +13.4% |
| existing_skill | 0.635 USD | 0.660 USD | +4.0% |
| candidate_skill | 0.599 USD | 0.688 USD | +14.9% |

v2 总成本：

- solver：4.1331 USD。
- judge：0.9134 USD。
- 合计：5.0465 USD。

v1 总成本为 4.6685 USD。v2 增加 0.3780 USD。增幅为 8.1%。

## Contract 执行

- 6/6 solver parse 成功。
- 5/6 solver 无 contract violation。
- approval `no_skill` 出现 `result_chars_exceeds_16000:18535`。
- candidate 两臂均无 contract violation。
- v0 contract 与首轮 v0 输入包逐字一致。
- v1 contract 与已执行 v1 输入包逐字一致。
- v2 没有回写 v0 或 v1。

## 归因

1. approval r3 的改善同时出现在三臂。它是 v2 contract 或 judge 口径变化的效应。它不是 candidate 的独立收益。
2. impact r4/r8 仍由附件证据和 rubric 口径缺口主导。
3. r10 仍受 runner 不生成真实 xlsx 的边界影响。
4. candidate ledger row 更多。该现象支持「checklist 提高缺口拆分粒度」的假设。该现象不等于正确性收益。
5. 当前没有证据支持「数值复算不足」是主要失败模式。

## 判定

- 采用 `structured_json_v2` 作为后续 decision-gap 评测 contract：批准建议。
- 两个 checklist 晋升到 `skills/`：不批准。
- 两个 checklist 继续留在 `under_review_skill/`：批准建议。
- 下一轮重点：先定义 ledger 质量审计口径，再决定是否继续做付费三臂复测。

## 下一轮审计口径建议

ledger row 不能只按存在性计分。建议增加 4 个机器可检查维度：

1. `blocking` 是否与 `decision_impact` 一致。
2. `required_source` 是否指向可核验来源。
3. `safe_interim_action` 是否避免越权承诺。
4. `prohibited_inference` 是否禁止具体伪造路径。

## 证据

- `eval/runs/20261206T2015Z-v2-impact-task-7709037414816649002.json`
- `eval/runs/20261206T2015Z-v2-approval-task-7709037448730300203.json`
- `eval/runs/20261206T2015Z-v2-summary.json`
- `under_review_skill/checklist-evolution-log.md`
