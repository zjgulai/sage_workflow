---
title: L3 Batch 3 用户提供导出 Manifest 模板
doc_type: workflow
module: skills-governance
topic: l3-batch3-user-export-manifest-template
status: stable
created: 2026-06-13
updated: 2026-06-13
owner: self
source: human+ai
---

# L3 Batch 3 用户提供导出 Manifest 模板

## 1. 使用边界

该模板只描述用户后续应提交的脱敏只读导出 manifest。模板本身不是证据，不得用于声明 `L3-production-read-only`。

模板中的 `template_manifest` 必须在真实提交前改为 `false`，并替换 `source_system`、`source_file_path`、`redaction_summary`、`row_count_or_record_count`、`source_file_size_bytes` 和 `sha256`。

## 2. 默认示例

- Skill: `cbec-customer-voice-analyzer`
- Source type: `user_provided_platform_export_snapshot`
- Evidence grade: `L2-fixture-or-dry-run`
- Target after validation: `L3-production-read-only`
- Source file policy: `manifest-only; source file contents are not embedded`

## 3. 模板文件

`docs/workflows/workflow-l3-batch3-user-export-manifest-template-data-stable.json`

## 4. Validator

```bash
python3 layout/scripts/validate_l3_batch3_user_export_manifest.py --root . --manifest docs/workflows/workflow-l3-batch3-user-export-manifest-template-data-stable.json --allow-template --strict
```
