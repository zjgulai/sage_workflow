---
title: L3 Batch 3 用户提供导出 Manifest 最小合规样例
doc_type: workflow
module: skills-governance
topic: l3-batch3-user-export-manifest-sample-valid
status: stable
created: 2026-06-13
updated: 2026-06-13
owner: self
source: human+ai
---

# L3 Batch 3 用户提供导出 Manifest 最小合规样例

## 1. 使用边界

该样例是非模板 manifest 的最小合规形态，用于验证 pass 路径。它使用假脱敏文件路径和合法 sha256 字符串，不读取导出文件正文，不证明该文件存在，也不得用于声明 `L3-production-read-only`。

## 2. 样例字段

- Skill: `cbec-customer-voice-analyzer`
- Source type: `user_provided_platform_export_snapshot`
- Template manifest: `False`
- Source file path: `tmp/outputs/tmp-user-provided-redacted-platform-export-20260613-01.csv`
- Evidence grade: `L2-fixture-or-dry-run`
- Target after validation: `L3-production-read-only`
- Source file policy: `manifest-only; source file contents are not embedded`

## 3. 样例文件

`docs/workflows/workflow-l3-batch3-user-export-manifest-sample-valid-data-stable.json`

## 4. Validator

```bash
python3 layout/scripts/validate_l3_batch3_user_export_manifest.py --root . --manifest docs/workflows/workflow-l3-batch3-user-export-manifest-sample-valid-data-stable.json --strict
```
