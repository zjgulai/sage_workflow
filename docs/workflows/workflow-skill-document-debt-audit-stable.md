---
title: Skill 文档债务与旧证据关系审计报告
doc_type: workflow
module: skills-governance
topic: skill-document-debt-audit
status: stable
created: 2026-06-11
updated: 2026-06-12
owner: self
source: human+ai
---

# Skill 文档债务与旧证据关系审计报告

## 1. 证据边界

本报告由 `layout/scripts/audit_skill_document_debt.py` 读取仓库本地文件生成。

证据等级：`L2-fixture-or-dry-run`。

本报告证明本地 Markdown 元信息、正式案例资产和旧 `tests/momcozy` 证据关系的结构状态；不证明真实外部平台执行、真实客户收益、生产恢复或生产写入已经发生。

## 2. 汇总指标

- Total skills: 81
- Formal markdown files: 407
- Formal frontmatter issues: 0
- Legacy Momcozy skills: 0
- Legacy Momcozy markdown files: 0
- Legacy Momcozy JSON files: 0
- Legacy Momcozy missing frontmatter entries: 0
- Legacy-only skills needing cases: 0
- No-case evidence skills: 0
- Blocking issues: 0
- Debt issues: 0
- Strict gate status: pass
- Legacy debt policy: `non_blocking_when_superseded_by_tests_cases`
- Recommended legacy action: `no_document_debt_action_required`

## 3. 旧证据关系

| Skill | Momcozy MD | Momcozy JSON | Frontmatter Debt | Legacy State |
|---|---:|---:|---:|---|
| none | 0 | 0 | 0 | `none` |

## 4. 债务样例

- none

## 5. 治理结论

正式 `tests/cases` 与 success-case 资产作为当前有效案例证据。旧 `tests/momcozy` 文件已迁入 `archive/experiments/legacy-momcozy/`，当前 Skill 目录内不再保留旧文件证据，不再作为唯一案例门禁来源。

Strict gate 只因正式案例 frontmatter 错误、legacy-only 未补 `tests/cases` 或完全缺少案例证据而失败。已归档的旧 `momcozy` 证据只作为历史夹具和迁移前对照材料保留。
