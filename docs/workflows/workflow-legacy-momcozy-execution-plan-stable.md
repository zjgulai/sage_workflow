---
title: 旧 Momcozy 债务清偿备份与执行清单
doc_type: workflow
module: skills-governance
topic: legacy-momcozy-execution-plan
status: stable
created: 2026-06-12
updated: 2026-06-12
owner: self
source: human+ai
---

# 旧 Momcozy 债务清偿备份与执行清单

## 0. 执行后状态

本文件是执行前备份与执行清单的历史快照。Path B / Path C 已在 `20260612T021155Z_legacy-momcozy-remediation` 执行完成；当前结果以 `docs/workflows/workflow-legacy-momcozy-execution-result-stable.md` 为准。

## 1. 证据边界

本清单由 `layout/scripts/plan_legacy_momcozy_execution.py` 读取本地 plan/preflight JSON 生成。

证据等级：`L2-fixture-or-dry-run`。

Mutation authorized: `False`。本清单只用于执行前审阅，不执行批量修改。

## 2. 汇总

- Execution readiness: `ready_for_explicit_confirmation`
- Blocking issues: 0
- Warnings: 1
- Path B operations: 414
- Path C operations: 483
- Unique backup sources: 483
- Machine-readable execution plan: `docs/workflows/workflow-legacy-momcozy-execution-plan-data-stable.json`

## 3. 备份策略

- Backup required before mutation: True
- Safe backup root template: `~/.Codex/file-history/{run_id}`
- Safe backup path strategy: `preserve_repo_relative_path_under_run_id`
- Flat backup template status: `unsafe_for_bulk_duplicate_basenames`
- Flat backup collision groups: 7
- Flat backup colliding entries: 483

## 4. Path B 样例

- `skills/bm-brand-voice-extractor/tests/momcozy/README.md` -> `~/.Codex/file-history/{run_id}/skills/bm-brand-voice-extractor/tests/momcozy/README.md`
- `skills/bm-brand-voice-extractor/tests/momcozy/acceptance-checklist.md` -> `~/.Codex/file-history/{run_id}/skills/bm-brand-voice-extractor/tests/momcozy/acceptance-checklist.md`
- `skills/bm-brand-voice-extractor/tests/momcozy/phase-a-summary.md` -> `~/.Codex/file-history/{run_id}/skills/bm-brand-voice-extractor/tests/momcozy/phase-a-summary.md`
- `skills/bm-brand-voice-extractor/tests/momcozy/phase-a-warnings-triage.md` -> `~/.Codex/file-history/{run_id}/skills/bm-brand-voice-extractor/tests/momcozy/phase-a-warnings-triage.md`
- `skills/bm-brand-voice-extractor/tests/momcozy/scenario-input.md` -> `~/.Codex/file-history/{run_id}/skills/bm-brand-voice-extractor/tests/momcozy/scenario-input.md`
- `skills/bm-brand-voice-extractor/tests/momcozy/scenario-output.md` -> `~/.Codex/file-history/{run_id}/skills/bm-brand-voice-extractor/tests/momcozy/scenario-output.md`
- `skills/bm-marketing-content-suite/tests/momcozy/README.md` -> `~/.Codex/file-history/{run_id}/skills/bm-marketing-content-suite/tests/momcozy/README.md`
- `skills/bm-marketing-content-suite/tests/momcozy/acceptance-checklist.md` -> `~/.Codex/file-history/{run_id}/skills/bm-marketing-content-suite/tests/momcozy/acceptance-checklist.md`

## 5. Path C 样例

- `skills/bm-brand-voice-extractor/tests/momcozy/README.md` -> `archive/experiments/legacy-momcozy/bm-brand-voice-extractor/README.md`; backup `~/.Codex/file-history/{run_id}/skills/bm-brand-voice-extractor/tests/momcozy/README.md`
- `skills/bm-brand-voice-extractor/tests/momcozy/acceptance-checklist.md` -> `archive/experiments/legacy-momcozy/bm-brand-voice-extractor/acceptance-checklist.md`; backup `~/.Codex/file-history/{run_id}/skills/bm-brand-voice-extractor/tests/momcozy/acceptance-checklist.md`
- `skills/bm-brand-voice-extractor/tests/momcozy/phase-a-summary.md` -> `archive/experiments/legacy-momcozy/bm-brand-voice-extractor/phase-a-summary.md`; backup `~/.Codex/file-history/{run_id}/skills/bm-brand-voice-extractor/tests/momcozy/phase-a-summary.md`
- `skills/bm-brand-voice-extractor/tests/momcozy/phase-a-warnings-triage.md` -> `archive/experiments/legacy-momcozy/bm-brand-voice-extractor/phase-a-warnings-triage.md`; backup `~/.Codex/file-history/{run_id}/skills/bm-brand-voice-extractor/tests/momcozy/phase-a-warnings-triage.md`
- `skills/bm-brand-voice-extractor/tests/momcozy/scenario-input.md` -> `archive/experiments/legacy-momcozy/bm-brand-voice-extractor/scenario-input.md`; backup `~/.Codex/file-history/{run_id}/skills/bm-brand-voice-extractor/tests/momcozy/scenario-input.md`
- `skills/bm-brand-voice-extractor/tests/momcozy/scenario-output.md` -> `archive/experiments/legacy-momcozy/bm-brand-voice-extractor/scenario-output.md`; backup `~/.Codex/file-history/{run_id}/skills/bm-brand-voice-extractor/tests/momcozy/scenario-output.md`
- `skills/bm-brand-voice-extractor/tests/momcozy/phase-a-validation.json` -> `archive/experiments/legacy-momcozy/bm-brand-voice-extractor/phase-a-validation.json`; backup `~/.Codex/file-history/{run_id}/skills/bm-brand-voice-extractor/tests/momcozy/phase-a-validation.json`
- `skills/bm-marketing-content-suite/tests/momcozy/README.md` -> `archive/experiments/legacy-momcozy/bm-marketing-content-suite/README.md`; backup `~/.Codex/file-history/{run_id}/skills/bm-marketing-content-suite/tests/momcozy/README.md`

## 6. Issues

| Severity | Code | Path | Message |
|---|---|---|---|
| warning | `EXE101` | `backup.flat_backup_name_template` | flat timestamp_original_filename backups collide; use safe per-run relative-path backups |

## 7. 结论

历史结论：本清单生成时只允许审阅执行清单、准备备份和等待显式确认。后续用户已授权 Path B / Path C，执行结果见 `docs/workflows/workflow-legacy-momcozy-execution-result-stable.md`；直接删除旧证据仍禁止。
