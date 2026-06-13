---
title: L3 Batch 3 用户提供只读导出候选池策略
doc_type: workflow
module: skills-governance
topic: l3-batch3-candidate-strategy
status: stable
created: 2026-06-13
updated: 2026-06-13
owner: self
source: human+ai
---

# L3 Batch 3 用户提供只读导出候选池策略

## 1. 证据边界

本策略由 `layout/scripts/plan_l3_batch3_candidate_strategy.py` 读取本地 L3 预案和本地证据包 registry 生成。

当前证据等级：`L2-fixture-or-dry-run`。

本策略只定义候选池、脱敏要求、验收字段和禁止动作；不读取外部系统，不连接平台账号，不接收未脱敏客户数据，不执行发送、发布、改价、订舱、库存、供应商、恢复、审批或写入动作。候选对象在用户提供脱敏只读导出并通过单独 validator 前，不得声明为 `L3-production-read-only`。

## 2. 汇总指标

- Strategy ID: `user-provided-readonly-batch3`
- Strategy mode: `candidate-pool-only`
- Registry package count: 2
- Covered skills: 10
- Source L3 candidates: 56
- Remaining L3 candidates: 46
- Pure repository-local remaining: 0
- User-provided candidates: 46
- Recommended candidate count: 8
- Network access required: `False`
- External system read performed: `False`
- Live side effect performed: `False`
- Blocking issues: 0
- Strict gate status: pass

## 3. 推荐 Batch 3 首批候选

| Skill | User-provided sources | Blocked live actions | Status |
|---|---|---|---|
| `cbec-customer-voice-analyzer` | `user_provided_platform_export_snapshot` | `none_detected` | `requires_user_provided_redacted_export` |
| `mkt-competitor-alternatives` | `user_provided_platform_export_snapshot` | `none_detected` | `requires_user_provided_redacted_export` |
| `seo-competitor-analyzer` | `user_provided_platform_export_snapshot` | `none_detected` | `requires_user_provided_redacted_export` |
| `cbec-product-attribute-analyzer` | `user_provided_platform_export_snapshot, user_provided_review_export` | `none_detected` | `requires_user_provided_redacted_export` |
| `gtm-icp-profiler` | `user_provided_readonly_export, user_provided_readonly_query_result` | `none_detected` | `requires_user_provided_redacted_export` |
| `pp-jtbd-analyzer` | `user_provided_platform_export_snapshot, user_provided_social_listening_export` | `none_detected` | `requires_user_provided_redacted_export` |
| `seo-technical-audit` | `user_provided_platform_export_snapshot, user_provided_readonly_crawl_report, user_provided_readonly_export, user_provided_search_console_export` | `none_detected` | `requires_user_provided_redacted_export` |
| `da-social-sentiment-tracker` | `user_provided_platform_export_snapshot, user_provided_readonly_export, user_provided_social_listening_export` | `none_detected` | `requires_user_provided_redacted_export` |

## 4. User-provided Source Counts

| Source type | Count |
|---|---:|
| `user_provided_bi_snapshot` | 5 |
| `user_provided_platform_export_snapshot` | 42 |
| `user_provided_readonly_crawl_report` | 2 |
| `user_provided_readonly_export` | 7 |
| `user_provided_readonly_query_result` | 6 |
| `user_provided_review_export` | 21 |
| `user_provided_search_console_export` | 4 |
| `user_provided_social_listening_export` | 6 |
| `user_provided_warehouse_snapshot` | 2 |

## 5. Live Action Risk Counts

| Live action risk | Count |
|---|---:|
| `ad_account_mutation` | 3 |
| `approval_required` | 16 |
| `budget_or_campaign_mutation` | 8 |
| `carrier_or_logistics_mutation` | 2 |
| `destructive_file_mutation` | 1 |
| `external_send` | 1 |
| `file_restore_or_recovery_mutation` | 1 |
| `inventory_or_erp_mutation` | 4 |
| `price_or_repricing_mutation` | 9 |
| `production_write` | 5 |
| `publish_or_cms_mutation` | 14 |
| `supplier_or_purchase_order_mutation` | 2 |

## 6. Redaction Gate

允许的用户提供来源：`user_provided_bi_snapshot`, `user_provided_platform_export_snapshot`, `user_provided_readonly_crawl_report`, `user_provided_readonly_export`, `user_provided_readonly_query_result`, `user_provided_review_export`, `user_provided_search_console_export`, `user_provided_social_listening_export`, `user_provided_warehouse_snapshot`。

必须随导出提交的 manifest 字段：`source_type`, `source_system`, `export_owner`, `export_created_at`, `redaction_summary`, `row_count_or_record_count`, `schema_or_column_manifest`, `source_file_size_bytes`, `sha256`, `side_effect_confirmed_false`, `contains_no_direct_identifiers`。

禁止来源包括未脱敏客户记录、凭证/session、由脚本执行的平台登录或生产查询、可变更操作日志和任何 live side effect 证据冒充 L3。

## 7. Gate Issues

- 未发现 Batch 3 候选池策略阻断项。

## 8. 推荐质量门禁

```bash
python3 layout/scripts/plan_l3_batch3_candidate_strategy.py --root . --strict
python3 layout/scripts/build_l3_readonly_evidence_registry.py --root . --strict
python3 layout/scripts/plan_production_readonly_evidence.py --root . --strict
python3 -m pytest tests/layout
```

该门禁只验证 Batch 3 候选池策略；不生成用户导出证据包，也不授权任何 live action。
