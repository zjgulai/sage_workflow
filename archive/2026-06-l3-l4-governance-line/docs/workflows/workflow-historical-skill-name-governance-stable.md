---
title: 历史 Skill 命名治理预案
doc_type: workflow
module: skills-governance
topic: historical-skill-name-governance
status: stable
created: 2026-06-15
updated: 2026-06-15
owner: self
source: human+ai
---

# 历史 Skill 命名治理预案

## 1. 边界

本预案只核对历史命名、推荐保留名、活跃目录、归档目录和 catalog 引用。

本轮不移动、不删除、不重命名任何 skill，不修改 catalog，不改变 runtime 路由。

## 2. 汇总指标

- Mapping count: 4
- Open action count: 0
- Mutation performed: `False`
- File move performed: `False`
- File delete performed: `False`
- Blocking issues: 0
- Strict gate status: pass

## 3. Status Counts

| Status | Count |
|---|---:|
| `archived` | 4 |

## 4. Mapping Entries

| Legacy Skill | Preferred Skill | Status | Legacy Active | Preferred Active |
|---|---|---|---:|---:|
| `bm-seo-geo-optimizer` | `seo-geo-optimizer` | `archived` | False | True |
| `cbec-jungle-scout-analyzer` | `cbec-product-data-analyzer` | `archived` | False | True |
| `scm-inventory-forecast-expert` | `scm-inventory-forecaster` | `archived` | False | True |
| `scm-supplier-evaluation` | `scm-supplier-evaluator` | `archived` | False | True |

## 5. Gate Issues

- 未发现历史命名治理预案阻断项。

## 6. 推荐质量门禁

```bash
python3 layout/scripts/plan_historical_skill_name_governance.py --root . --strict
python3 -m pytest tests/layout
```

该门禁只验证命名治理计划完整性；不执行归档、删除、移动或 catalog 修改。
