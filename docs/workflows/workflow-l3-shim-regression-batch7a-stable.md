---
title: Skill 管理 Shim L3 回归提升 Batch 7-A
doc_type: workflow
module: skills-governance
topic: l3-shim-regression-batch7a
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Skill 管理 Shim L3 回归提升 Batch 7-A

## 1. 证据边界

本文件记录 `lute-skills-eval` 和 `lute-skills-opt` 的 L3 回归提升。本批次只验证本地 Python 脚本行为，不执行真实 Skill 评分优化、不生成真实评估报告，也不证明发布质量。

证据等级：`L2-fixture-or-dry-run` 加本地 Python 回归测试。覆盖报告中按项目口径计为 L3。

本批次证明：

- 两个 `validate-skill.py` shim 能从自身路径定位仓库根目录。
- 两个 shim 能委托 `lute-skills-creator/scripts/validate-skill.py` 作为唯一 validator 权威源。
- 两个 shim 对无效 Skill 保留 canonical validator 的失败语义。

本批次不证明：

- Skill 实际评估分数真实反映业务质量。
- 自动优化流程已经执行或发布。
- 外部模型、平台或用户场景已经验证。

## 2. 覆盖对象

| Skill | Test File | Regression Focus |
|---|---|---|
| `lute-skills-eval` | `skills/lute-skills-eval/tests/test_eval_validate_skill_shim_regressions.py` | repo root 定位、canonical validator 委托、无效 Skill 失败语义 |
| `lute-skills-opt` | `skills/lute-skills-opt/tests/test_opt_validate_skill_shim_regressions.py` | repo root 定位、canonical validator 委托、无效 Skill 失败语义 |

## 3. 审计结果

Batch 7-A 执行后：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 success-case 的 Skill | 81 |
| 有 `tests/cases` 的 Skill | 81 |
| 有 Python 回归测试的 Skill | 11 |
| Gate issues | 0 |

覆盖等级：

| Level | 数量 |
|---|---:|
| L0 | 0 |
| L1 | 0 |
| L2 | 70 |
| L3 | 11 |
| missing | 0 |

## 4. 下一步

下一阶段不应继续给纯创意、文案或战略型 Skill 硬加 Python 测试。优先做两件事：抽样复测高风险 L2 案例的内容质量；清理历史 Markdown frontmatter、旧 `tests/momcozy` 与正式 `tests/cases` 的关系说明。
