---
title: 旧 Momcozy 测试证据治理策略
doc_type: workflow
module: skills-governance
topic: legacy-momcozy-evidence-governance
status: stable
created: 2026-06-11
updated: 2026-06-12
owner: self
source: human+ai
---

# 旧 Momcozy 测试证据治理策略

## 1. 证据边界

[事实] 旧 `tests/momcozy` 文件已按授权执行 Path B + Path C：先补最小 frontmatter，再迁入 `archive/experiments/legacy-momcozy/`。

[事实] 这些文件来自统一模拟业务夹具，不是客户数据、线上执行记录、平台真实回执或授权外部动作日志。

[事实] 当前最高证据等级仍只能标注为 `L2-fixture-or-dry-run`。归档迁移只证明本地仓库结构治理已执行，不提升任何 Skill 的业务证明等级。

[禁止] 不得把旧 `momcozy` 文档表述为真实客户案例、生产可用证明、外部平台执行证明、Listing 发布证明、供应商询价证明、视频生成证明或市场验证证明。

## 2. 当前审计结论

[事实] `audit_skill_document_debt.py --strict` 的当前结果：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 正式案例 Markdown | 407 |
| 正式 Markdown frontmatter 阻断问题 | 0 |
| Skill 目录内旧 `tests/momcozy` 文件 | 0 |
| 已归档旧 `momcozy` 文件 | 483 |
| 已归档旧 `momcozy` Markdown | 414 |
| 已归档旧 `momcozy` JSON | 69 |
| 已归档旧 Markdown frontmatter 缺失 | 0 |
| legacy-only 仍需补 `tests/cases` 的 Skill | 0 |
| 文档债务 strict gate | pass |

[事实] 81 个 Skill 已全部具备 `tests/cases` 和 success-case 文档。旧 `momcozy` 不再是任何 Skill 的唯一案例来源。

[事实] 69 个空 `tests/momcozy` 目录仍保留在原 Skill 目录下；本轮授权范围不包含删除空目录。

[推断] 旧 `momcozy` 的主要价值已经从“当前覆盖门禁”转为“历史夹具证据、回溯材料、迁移前对照样本”。

## 3. 治理决策

当前正式口径：

1. `tests/cases` 是当前 Skill 案例测试的正式证据来源。
2. `examples/*success-case*stable.md` 是对外可复用成功案例的正式入口。
3. `archive/experiments/legacy-momcozy/` 是旧 `momcozy` 历史证据的唯一长期保留位置。
4. 空 `tests/momcozy` 目录已按单独授权删除。
5. 后续不得重新引入 `tests/momcozy` 作为当前案例证据目录。

反面论证：保留空 `tests/momcozy` 目录可降低路径 churn；但目录内已无文件，旧证据已归档且有备份，继续保留空目录只会制造导航噪音。当前更稳路径是保留 archive 与 file-history，不恢复空目录。

## 4. 已执行路径

### Path B：批量补最小 frontmatter

状态：已执行。

结果：

- 414 个旧 Markdown 已补最小 YAML frontmatter。
- `status=deprecated`。
- 原始文件已在迁移前备份。

### Path C：归档迁移旧证据

状态：已执行。

结果：

- 483 个旧文件已迁入 `archive/experiments/legacy-momcozy/`。
- 迁移前备份目录：`~/.Codex/file-history/20260612T021155Z_legacy-momcozy-remediation`。
- 执行结果文档：`docs/workflows/workflow-legacy-momcozy-execution-result-stable.md`。
- 机器可读结果：`docs/workflows/workflow-legacy-momcozy-execution-result-data-stable.json`。

### 空目录清理

状态：已执行。

结果：

- 69 个空 `skills/*/tests/momcozy` 目录已删除。
- 执行前 manifest：`~/.Codex/file-history/20260612T023329Z_empty-momcozy-directory-cleanup/empty-momcozy-directory-manifest.json`。
- 执行结果文档：`docs/workflows/workflow-empty-momcozy-directory-cleanup-result-stable.md`。
- 机器可读结果：`docs/workflows/workflow-empty-momcozy-directory-cleanup-result-data-stable.json`。

### Path D：删除旧证据

状态：禁止。

原因：

- 旧证据已通过 archive 保留，不需要删除历史材料。
- 删除无法提升实际案例质量。
- 删除会降低迁移可追溯性。

## 5. 后续门禁

任何后续涉及旧 `momcozy` archive、备份或路径恢复的批量操作，都必须执行：

1. 创建会话级备份。
2. 明确变更范围和路径映射。
3. 运行 `python3 layout/scripts/audit_skill_case_coverage.py --root . --strict --json`。
4. 运行 `python3 layout/scripts/audit_skill_document_debt.py --root . --strict --json`。
5. 运行 `python3 -m pytest tests/layout`。
6. 运行 `python3 layout/scripts/validate_graph_consistency.py`。
7. 运行 `git diff --check`。

门禁解释：

- 覆盖审计必须保持 `with_case_tests=81`、`with_success_cases=81`、`issue_count=0`。
- 文档债务审计必须保持 `blocking_issue_count=0`、`debt_issue_count=0`。
- 旧 `momcozy` 不得重新成为任何 Skill 的唯一案例来源。

## 6. 下一步

旧 `momcozy` 证据治理的结构清理已闭环。后续重点转为继续提升 L2 Skill 的 L3 回归测试覆盖，不再围绕旧 `tests/momcozy` 目录做当前案例治理。
