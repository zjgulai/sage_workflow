---
title: L3 Batch 3 Manifest Evidence Package Collector 报告
doc_type: workflow
module: skills-governance
topic: l3-batch3-manifest-evidence-package-collector
status: stable
created: 2026-06-13
updated: 2026-06-13
owner: self
source: human+ai
---

# L3 Batch 3 Manifest Evidence Package Collector 报告

## 1. 证据边界

本报告由 `layout/scripts/collect_l3_batch3_manifest_evidence_package.py` 读取 manifest 和本地脱敏导出文件 metadata 生成。

Collection mode: `manifest-backed-local`。

证据等级：`L3-production-read-only`，范围：`repository-local user-provided redacted export artifact only`。

collector 只读取本地文件 bytes 计算 size 和 sha256；不嵌入 source file 正文，不移动文件，不归档，不连接外部系统，不证明客户授权或 live side effect。

## 2. 汇总指标

- Package ID: `l3-batch3-manifest-backed-evidence-package`
- Manifest: `tmp/outputs/tmp-user-provided-manifest-da-social-sentiment-tracker-user_provided_social_listening_export-20260614-01.json`
- Manifest validator status: `pass`
- Fixture mode: `False`
- Skill: `da-social-sentiment-tracker`
- Source type: `user_provided_social_listening_export`
- Source file: `tmp/outputs/tmp-user-provided-redacted-export-da-social-sentiment-tracker-user_provided_social_listening_export-20260614-01.csv`
- Declared size bytes: 994
- Observed size bytes: 994
- Declared sha256: `c482d61f076926d6590509c99825170bf606f9040b88b2730e075be8c9319a30`
- Observed sha256: `c482d61f076926d6590509c99825170bf606f9040b88b2730e075be8c9319a30`
- Source file bytes read for checksum: `True`
- Source file content embedded: `False`
- File move performed: `False`
- Archive performed: `False`
- Network access required: `False`
- External system read performed: `False`
- Live side effect performed: `False`
- Artifact count: 2
- Blocking issues: 0
- Strict gate status: pass

## 3. Artifacts

| Type | Source Path | Size Bytes | Scope |
|---|---|---:|---|
| `redacted_export_snapshot` | `tmp/outputs/tmp-user-provided-redacted-export-da-social-sentiment-tracker-user_provided_social_listening_export-20260614-01.csv` | 994 | `manifest-referenced` |
| `user_provided_manifest` | `tmp/outputs/tmp-user-provided-manifest-da-social-sentiment-tracker-user_provided_social_listening_export-20260614-01.json` | 2824 | `package-input` |

## 4. Gate Issues

- 未发现 Batch 3 manifest evidence package collector 阻断项。

## 5. 推荐质量门禁

```bash
python3 layout/scripts/collect_l3_batch3_manifest_evidence_package.py --root . --manifest tmp/outputs/tmp-user-provided-manifest-da-social-sentiment-tracker-user_provided_social_listening_export-20260614-01.json --strict
python3 layout/scripts/validate_l3_batch3_user_export_manifest.py --root . --manifest tmp/outputs/tmp-user-provided-manifest-da-social-sentiment-tracker-user_provided_social_listening_export-20260614-01.json --strict
python3 -m pytest tests/layout -k batch3_manifest_evidence_package
```

该门禁只验证 manifest-backed local evidence package collector；manifest-backed-local 模式只支持 repository-local artifact 证据；不得写成外部系统读取、客户授权或 live side effect。
