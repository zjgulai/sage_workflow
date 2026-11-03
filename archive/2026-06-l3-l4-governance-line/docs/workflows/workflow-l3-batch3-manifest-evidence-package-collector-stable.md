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

Collection mode: `fixture-dry-run`。

证据等级：`L2-fixture-or-dry-run`，范围：`fixture-local redacted export checksum only`。

collector 只读取本地文件 bytes 计算 size 和 sha256；不嵌入 source file 正文，不移动文件，不归档，不连接外部系统，不证明客户授权或 live side effect。

## 2. 汇总指标

- Package ID: `l3-batch3-manifest-backed-evidence-package`
- Manifest: `tests/fixtures/l3-batch3-manifest-evidence-package/l3-batch3-redacted-export-manifest-fixture-20260613-01.json`
- Manifest validator status: `pass`
- Fixture mode: `True`
- Skill: `cbec-customer-voice-analyzer`
- Source type: `user_provided_platform_export_snapshot`
- Source file: `tests/fixtures/l3-batch3-manifest-evidence-package/l3-batch3-redacted-export-fixture-20260613-01.csv`
- Declared size bytes: 138
- Observed size bytes: 138
- Declared sha256: `9f703fa5ae74fccc4a19efdfeef4c2a30afb8d74960dcb6eafa462ad6a113bae`
- Observed sha256: `9f703fa5ae74fccc4a19efdfeef4c2a30afb8d74960dcb6eafa462ad6a113bae`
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
| `redacted_export_snapshot` | `tests/fixtures/l3-batch3-manifest-evidence-package/l3-batch3-redacted-export-fixture-20260613-01.csv` | 138 | `manifest-referenced` |
| `user_provided_manifest` | `tests/fixtures/l3-batch3-manifest-evidence-package/l3-batch3-redacted-export-manifest-fixture-20260613-01.json` | 2554 | `package-input` |

## 4. Gate Issues

- 未发现 Batch 3 manifest evidence package collector 阻断项。

## 5. 推荐质量门禁

```bash
python3 layout/scripts/collect_l3_batch3_manifest_evidence_package.py --root . --manifest tests/fixtures/l3-batch3-manifest-evidence-package/l3-batch3-redacted-export-manifest-fixture-20260613-01.json --fixture-mode --strict
python3 layout/scripts/validate_l3_batch3_user_export_manifest.py --root . --manifest tests/fixtures/l3-batch3-manifest-evidence-package/l3-batch3-redacted-export-manifest-fixture-20260613-01.json --strict
python3 -m pytest tests/layout -k batch3_manifest_evidence_package
```

该门禁只验证 manifest-backed local evidence package collector；fixture 模式不得写成真实用户导出、生产读取或 L3 晋升。
