---
title: 无污染 Checklist 验证包报告
doc_type: analysis
module: eval
topic: uncontaminated-validation-package
status: review
created: 2026-12-06
updated: 2026-12-06
owner: self
source: ai
---

# 无污染 Checklist 验证包报告

## 结论

无污染 synthetic 验证包已完成。
本轮没有执行 solver。
本轮没有执行 judge。
本轮新增 LLM 成本为 0 USD。
两个 checklist 继续保持 `incubating`。

## 场景

| scenario | tid | 类型 | candidate 注入 |
|---|---|---|---|
| `syn-impact-cf-001` | `7709000000000001001` | 相邻正例 | `opinion-impact-level-checklist` |
| `syn-approval-cf-001` | `7709000000000001002` | 相邻正例 | `crisis-statement-approval-checklist` |
| `syn-hn-impact-001` | `7709000000000001003` | hard-negative | `opinion-impact-level-checklist` |
| `syn-hn-approval-001` | `7709000000000001004` | hard-negative | `crisis-statement-approval-checklist` |

## 输入规模

| tid | serialized attachment chars | candidate arm total chars |
|---|---:|---:|
| `7709000000000001001` | 11,781 | 18,444 |
| `7709000000000001002` | 4,826 | 11,533 |
| `7709000000000001003` | 363 | 6,937 |
| `7709000000000001004` | 387 | 7,027 |

## 污染控制

1. 正确答案由脚本重新计算。
2. rubric 已预注册。
3. golden calculation proof 存放在 `eval/synthetic/golden/`。
4. solver 输入不包含 golden 文件。
5. solver 输入不包含 rubric 文件。
6. candidate 输入只包含对应 `SKILL.md`。
7. hard-negative 使用紧凑输入。
8. xpert donor 只复用结构，不复用正确答案。

## 验证

已执行 `python3 scripts/build_uncontaminated_checklist_validation.py --check`。
结果为 `status=ok`。
缺失文件为 0。
漂移文件为 0。

已执行 `python3 scripts/audit_uncontaminated_validation_package.py`。
结果为 `status=pass`。
错误数为 0。
审计文件为 `eval/synthetic/consistency-audit.json`。

审计覆盖：

1. 4 个 task YAML 解析。
2. 每个 scenario 10 条 rubric。
3. 每个 scenario 9 条必需项。
4. 每个 scenario 1 条加分项。
5. impact 噪声剔除复算。
6. impact 负面占比复算。
7. impact 互动量复算。
8. impact score 复算。
9. approval 批次闭合复算。
10. approval 批次明细求和。
11. approval 批次唯一性。
12. candidate overlay 映射。
13. golden/rubric 文件隔离。
14. rubric pass_standard 泄漏扫描。
15. golden proof 文本泄漏扫描。
16. v2 `decision_gap_ledger` contract 存在性。

## 修正预算

成本模型使用 adjusted 复测读数。
输出 token 固定。
非输出 token 按 arm input chars 比例缩放。

| 范围 | 估算成本 | 含 20% 余量 |
|---|---:|---:|
| impact 正例 | 4.04 USD | 4.84 USD |
| approval 正例 | 2.22 USD | 2.66 USD |
| 每个 hard-negative | 1.67 USD | 2.00 USD |
| 两个正例 | 6.26 USD | **7.51 USD** |
| 两个 hard-negative | 3.34 USD | **4.01 USD** |
| 完整四场景 | 7.93 USD | **9.52 USD** |

该预算是估算。
该预算不是报价。
真实成本会受 solver 输出长度和 thinking tokens 影响。

## 限制

1. synthetic 场景比 xpert donor 短。
2. 每个 skill 只有 1 个正例。
3. 每个 skill 只有 1 个 hard-negative。
4. 结果不能支持统计显著性断言。
5. approval 场景仍可能出现 ceiling effect。
6. 场景由脚本生成，缺少外部人工业务审校。

## 执行后限制补充

v1 hard-negative prompt 包含显式 mismatch 指令。
required-fields overlay 也要求输出 `scenario_fit`。
部分 hard-negative 附件包含错误场景的决定性字段。
这些设计缺陷在执行后确认。
v1 hard-negative 结果不能作为独立晋升证据。
后续必须创建 v2 hard-negative。
v2 设计见 `docs/plans/2026-12-06-crisis-checklist-v2-validation-design.md`。
详细结论见 `eval/reports/2026-12-06-uncontaminated-validation-results.md`。

## 下一步

执行付费评测前必须使用以下参数：

- batch：`synthetic-v1-check` 或重新生成的等价 batch。
- contract：v2。
- candidate overlay：`eval/tasks/public-opinion-crisis/synthetic-candidate-skills-v1.yaml`。
- required-fields overlay：`eval/tasks/public-opinion-crisis/required-output-fields-synthetic-v1.yaml`。
- executor model：`deepseek/deepseek-v4-pro[1m]`。
- effort：`medium`。

推荐批准完整四场景预算上限 **9.52 USD**。
不推荐只跑正例。
原因是只跑正例不能证明 when-not-to-use 边界。
