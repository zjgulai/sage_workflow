---
title: L3 Batch 3 Manifest 接收前 Preflight SOP
doc_type: workflow
module: skills-governance
topic: l3-batch3-manifest-preflight-sop
status: stable
created: 2026-06-13
updated: 2026-06-13
owner: self
source: human+ai
---

# L3 Batch 3 Manifest 接收前 Preflight SOP

## 1. 证据边界

本 SOP 由 `layout/scripts/build_l3_batch3_manifest_preflight_sop.py` 生成。

当前证据等级：`L2-fixture-or-dry-run`。

本 SOP 只定义用户提交 manifest 前的接收规则；不接收真实导出文件，不读取导出正文，不计算真实文件 checksum，不连接外部系统，不证明生产读取、客户授权或 live side effect。

## 2. 汇总指标

- SOP ID: `l3-batch3-user-export-manifest-intake-preflight`
- Candidate pool count: 46
- Incoming manifest directory: `tmp/outputs/`
- Incoming redacted export directory: `tmp/outputs/`
- Validated report directory: `docs/workflows/`
- Source file content read: `False`
- Network access required: `False`
- External system read performed: `False`
- Live side effect performed: `False`
- Blocking issues: 0
- Strict gate status: pass

## 3. 一页 Preflight Checklist

| Step | Title | Requirement | Blocking |
|---|---|---|---|
| `preflight-01` | `confirm-candidate-pool` | skill must exist in the current Batch 3 candidate pool | `True` |
| `preflight-02` | `place-incoming-files-under-tmp` | incoming manifest and redacted export snapshots start in tmp/outputs; do not place unverified user files in docs or skills | `True` |
| `preflight-03` | `use-non-template-manifest` | template_manifest must be false for real intake | `True` |
| `preflight-04` | `match-source-type-to-skill` | source_type must be one of the candidate skill's user_provided_sources | `True` |
| `preflight-05` | `complete-required-fields` | all manifest schema fields must be present and non-placeholder | `True` |
| `preflight-06` | `acknowledge-redaction-and-forbidden-claims` | manifest must acknowledge all redaction rules and forbidden claims | `True` |
| `preflight-07` | `block-embedded-source-content` | manifest must not include source records, rows, raw text, credentials, or customer data | `True` |
| `preflight-08` | `run-strict-validator` | validator strict gate must pass before any evidence package work starts | `True` |

## 4. 文件命名与放置

- Incoming manifest: `tmp/outputs/tmp-user-provided-manifest-[skill]-[source-type]-[YYYYMMDD]-[nn].json`
- Incoming redacted export: `tmp/outputs/tmp-user-provided-redacted-export-[skill]-[source-type]-[YYYYMMDD]-[nn].[csv|json|parquet]`
- Validated report: `docs/workflows/workflow-l3-batch3-user-export-manifest-[skill]-[source-type]-validator-stable.md`

未通过 validator 前，用户提交的 manifest 和导出快照只进入 `tmp/outputs/`，不得放入 `docs/`、`skills/` 或根目录。

## 5. 必填字段与安全标志

必填字段：

- `schema_version`
- `created`
- `updated`
- `manifest_id`
- `manifest_kind`
- `template_manifest`
- `skill`
- `source_type`
- `source_system`
- `source_file_path`
- `source_file_policy`
- `export_owner`
- `export_created_at`
- `redaction_summary`
- `row_count_or_record_count`
- `schema_or_column_manifest`
- `source_file_size_bytes`
- `sha256`
- `side_effect_confirmed_false`
- `contains_no_direct_identifiers`
- `contains_no_credentials`
- `contains_no_payment_data`
- `contains_no_raw_customer_records`
- `network_access_required`
- `external_system_read_performed`
- `live_side_effect_performed`
- `source_file_content_embedded`
- `query_execution_performed_by_script`
- `evidence_grade`
- `target_evidence_grade_after_validation`
- `forbidden_claims_acknowledged`
- `redaction_rules_acknowledged`

必须为 `False` 的字段：

- `network_access_required`
- `external_system_read_performed`
- `live_side_effect_performed`
- `source_file_content_embedded`
- `query_execution_performed_by_script`

必须为 `True` 的字段：

- `side_effect_confirmed_false`
- `contains_no_direct_identifiers`
- `contains_no_credentials`
- `contains_no_payment_data`
- `contains_no_raw_customer_records`

## 6. 禁止字段

- `body`
- `content`
- `contents`
- `cookie`
- `credentials`
- `customer_data`
- `personal_data`
- `raw`
- `raw_content`
- `raw_text`
- `records`
- `rows`
- `sample_data`
- `source_content`
- `text`
- `token`

## 7. 支持声明与禁止声明

支持声明：

- manifest intake preflight has a reproducible checklist
- validator can reject template placeholders, unknown skills, wrong source_type, unsafe flags, and embedded content keys
- no source file content is read by the preflight SOP or validator

禁止声明：

- do not claim the user has submitted a real export
- do not claim the referenced export file exists
- do not claim source file checksum was computed by the validator
- do not claim production read-only evidence has been collected
- do not claim customer approval, live execution, or L3 promotion

## 8. 审计命令

```bash
python3 layout/scripts/validate_l3_batch3_user_export_manifest.py --root . --manifest tmp/outputs/tmp-user-provided-manifest-[skill]-[source-type]-[YYYYMMDD]-[nn].json --strict
python3 layout/scripts/plan_l3_batch3_candidate_strategy.py --root . --strict
python3 -m pytest tests/layout -k batch3_user_export_manifest
```

## 9. Gate Issues

- 未发现 manifest 接收前 preflight SOP 阻断项。
