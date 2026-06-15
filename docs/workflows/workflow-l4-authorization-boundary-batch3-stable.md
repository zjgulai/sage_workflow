---
title: L4 授权边界 Batch3 预案
doc_type: workflow
module: skills-governance
topic: l4-authorization-boundary-batch3
status: stable
created: 2026-06-15
updated: 2026-06-15
owner: self
source: human+ai
---

# L4 授权边界 Batch3 预案

## 1. 边界

本预案只读取仓库本地 catalog、skill 文件和 fixture 上下文，生成 L4 授权边界台账。

它不连接外部系统，不读取生产账号，不发送、不发布、不改价、不订舱、不写库、不恢复文件，也不创建任何 live side effect。

Batch ID: `l4-authorization-boundary-batch3`。

未授权前最高证据等级：`L3-production-read-only-preflight-only`。

授权执行后才允许声明：`L4-authorized-live-action`。

## 2. 汇总指标

- L4 skills: 16
- Network access required: `False`
- External system read performed: `False`
- Live side effect performed: `False`
- Blocking issues: 0
- Strict gate status: pass

## 3. Blocked Live Action Counts

| Blocked Action | Skill Count |
|---|---:|
| `ad_account_mutation` | 1 |
| `approval_required` | 8 |
| `budget_or_campaign_mutation` | 3 |
| `carrier_or_logistics_mutation` | 2 |
| `external_send` | 3 |
| `file_restore_or_recovery_mutation` | 2 |
| `inventory_or_erp_mutation` | 6 |
| `price_or_repricing_mutation` | 3 |
| `production_write` | 4 |
| `publish_or_cms_mutation` | 3 |
| `supplier_or_purchase_order_mutation` | 6 |

## 4. L4 Skill Entries

| Skill | Blocked Live Actions | Max Grade Without Authorization |
|---|---|---|
| `ecom-platform-price-monitor` | `price_or_repricing_mutation` | `L3-production-read-only-preflight-only` |
| `file-history-manager` | `file_restore_or_recovery_mutation` | `L3-production-read-only-preflight-only` |
| `gtm-outreach-automation` | `approval_required, external_send` | `L3-production-read-only-preflight-only` |
| `mkt-cold-email` | `external_send` | `L3-production-read-only-preflight-only` |
| `mkt-email-sequence` | `external_send, file_restore_or_recovery_mutation, publish_or_cms_mutation` | `L3-production-read-only-preflight-only` |
| `mkt-launch-strategy` | `approval_required, budget_or_campaign_mutation, publish_or_cms_mutation` | `L3-production-read-only-preflight-only` |
| `mkt-paid-ads` | `approval_required, budget_or_campaign_mutation, production_write` | `L3-production-read-only-preflight-only` |
| `mkt-social-content` | `production_write, publish_or_cms_mutation` | `L3-production-read-only-preflight-only` |
| `scm-inventory-forecast-expert` | `inventory_or_erp_mutation, production_write, supplier_or_purchase_order_mutation` | `L3-production-read-only-preflight-only` |
| `scm-inventory-forecaster` | `approval_required, inventory_or_erp_mutation, supplier_or_purchase_order_mutation` | `L3-production-read-only-preflight-only` |
| `scm-logistics-optimizer` | `carrier_or_logistics_mutation, inventory_or_erp_mutation, supplier_or_purchase_order_mutation` | `L3-production-read-only-preflight-only` |
| `scm-logistics-tracker` | `carrier_or_logistics_mutation, inventory_or_erp_mutation, price_or_repricing_mutation, supplier_or_purchase_order_mutation` | `L3-production-read-only-preflight-only` |
| `scm-supplier-evaluation` | `approval_required, inventory_or_erp_mutation, supplier_or_purchase_order_mutation` | `L3-production-read-only-preflight-only` |
| `scm-supplier-evaluator` | `approval_required, inventory_or_erp_mutation, supplier_or_purchase_order_mutation` | `L3-production-read-only-preflight-only` |
| `so-amazon-ppc-analyzer` | `ad_account_mutation, approval_required, budget_or_campaign_mutation, production_write` | `L3-production-read-only-preflight-only` |
| `so-ecommerce-price-monitor` | `approval_required, price_or_repricing_mutation` | `L3-production-read-only-preflight-only` |

## 5. Required Authorization Record Fields

- `request_id`
- `human_approver`
- `approved_skill`
- `approved_external_system`
- `approved_live_action`
- `approved_scope`
- `approved_time_window`
- `rollback_or_cancel_path`
- `execution_log_path`
- `human_confirm_decision`
- `human_confirm_notes`

## 6. Gate Issues

- 未发现 L4 授权边界预案阻断项。

## 7. 推荐质量门禁

```bash
python3 layout/scripts/plan_l4_authorization_boundary.py --root . --strict
python3 layout/scripts/plan_production_readonly_evidence.py --root . --strict
python3 -m pytest tests/layout
```

该门禁只验证 L4 授权边界完整性；不授权任何外部读取或 live action。
