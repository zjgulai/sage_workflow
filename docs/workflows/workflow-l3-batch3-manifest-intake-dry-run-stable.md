---
title: L3 Batch 3 Manifest Intake Dry-run 报告
doc_type: workflow
module: skills-governance
topic: l3-batch3-manifest-intake-dry-run
status: stable
created: 2026-06-13
updated: 2026-06-13
owner: self
source: human+ai
---

# L3 Batch 3 Manifest Intake Dry-run 报告

## 1. 证据边界

本报告由 `layout/scripts/run_l3_batch3_manifest_intake_dry_run.py` 生成。

当前证据等级：`L2-fixture-or-dry-run`。

该 dry-run 只读取 `tmp/outputs/` 下匹配的 manifest JSON 并调用 manifest validator；不移动文件，不归档，不读取导出正文，不计算真实导出 checksum，不连接外部系统，不证明生产读取、客户授权或 L3 晋升。

## 2. 汇总指标

- Intake mode: `dry-run`
- Manifest glob: `tmp/outputs/tmp-user-provided-manifest-*.json`
- Empty queue allowed: `True`
- Manifest count: 8
- Valid manifests: 8
- Failed manifests: 0
- Manifest validator issues: 0
- Source file content read: `False`
- File move performed: `False`
- Archive performed: `False`
- Evidence grade promoted: `False`
- Network access required: `False`
- External system read performed: `False`
- Live side effect performed: `False`
- Preflight SOP status: `pass`
- Blocking issues: 0
- Strict gate status: pass

## 3. Manifest Reports

| Manifest | Skill | Source Type | Status | Issues |
|---|---|---|---|---:|
| `tmp/outputs/tmp-user-provided-manifest-cbec-customer-voice-analyzer-user-provided-platform-export-snapshot-20260614-01.json` | `cbec-customer-voice-analyzer` | `user_provided_platform_export_snapshot` | `pass` | 0 |
| `tmp/outputs/tmp-user-provided-manifest-cbec-product-attribute-analyzer-user_provided_platform_export_snapshot-20260614-01.json` | `cbec-product-attribute-analyzer` | `user_provided_platform_export_snapshot` | `pass` | 0 |
| `tmp/outputs/tmp-user-provided-manifest-da-social-sentiment-tracker-user_provided_social_listening_export-20260614-01.json` | `da-social-sentiment-tracker` | `user_provided_social_listening_export` | `pass` | 0 |
| `tmp/outputs/tmp-user-provided-manifest-gtm-icp-profiler-user_provided_readonly_query_result-20260614-01.json` | `gtm-icp-profiler` | `user_provided_readonly_query_result` | `pass` | 0 |
| `tmp/outputs/tmp-user-provided-manifest-mkt-competitor-alternatives-user_provided_platform_export_snapshot-20260614-01.json` | `mkt-competitor-alternatives` | `user_provided_platform_export_snapshot` | `pass` | 0 |
| `tmp/outputs/tmp-user-provided-manifest-pp-jtbd-analyzer-user_provided_social_listening_export-20260614-01.json` | `pp-jtbd-analyzer` | `user_provided_social_listening_export` | `pass` | 0 |
| `tmp/outputs/tmp-user-provided-manifest-seo-competitor-analyzer-user_provided_platform_export_snapshot-20260614-01.json` | `seo-competitor-analyzer` | `user_provided_platform_export_snapshot` | `pass` | 0 |
| `tmp/outputs/tmp-user-provided-manifest-seo-technical-audit-user_provided_readonly_crawl_report-20260614-01.json` | `seo-technical-audit` | `user_provided_readonly_crawl_report` | `pass` | 0 |

## 4. Audit Commands

```bash
python3 layout/scripts/run_l3_batch3_manifest_intake_dry_run.py --root . --manifest-glob 'tmp/outputs/tmp-user-provided-manifest-*.json' --strict
python3 layout/scripts/build_l3_batch3_manifest_preflight_sop.py --root . --strict
python3 -m pytest tests/layout -k 'batch3_user_export_manifest or manifest_intake_dry_run'
```

## 5. Gate Issues

- 未发现 Batch 3 manifest intake dry-run 阻断项。
