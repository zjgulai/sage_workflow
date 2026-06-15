---
title: L3 只读证据采集清单 Batch 1
doc_type: workflow
module: skills-governance
topic: l3-readonly-evidence-collection-batch1
status: stable
created: 2026-06-13
updated: 2026-06-13
owner: self
source: human+ai
---

# L3 只读证据采集清单 Batch 1

## 1. 证据边界

本清单由 `layout/scripts/plan_l3_readonly_evidence_collection.py` 读取仓库本地文件生成。

当前证据等级：`L2-fixture-or-dry-run`。

本清单只规划低风险本地资产采集。不执行采集、不连接外部系统、不读取生产账号、不产生 live side effect。清单完成前，不得将对象声明为 L3。

## 2. 汇总指标

- Batch ID: `local-assets-batch1`
- Source L3 candidates: 49
- Eligible candidates: 6
- Excluded user-provided candidates: 41
- Excluded prefix candidates: 0
- Selected skills: 6
- Collection mode: `plan-only`
- Batch underfill allowed: `True`
- Network access required: `False`
- External system read performed: `False`
- Live side effect performed: `False`
- Blocking issues: 0
- Strict gate status: pass
- Selection policy: local-only l3_candidate_readonly entries with kee-/lute-skills- prefixes, sorted by local knowledge/governance priority and live-action risk

## 3. Batch 1 Entries

| Skill | Required Paths | Optional Paths | Status |
|---|---:|---:|---|
| `kee-semantic-bucketer` | 4 | 8 | `planned_not_executed` |
| `kee-semantic-density-analyzer` | 4 | 9 | `planned_not_executed` |
| `kee-mece-knowledge-extractor` | 4 | 9 | `planned_not_executed` |
| `kee-semantic-document-chunker` | 4 | 9 | `planned_not_executed` |
| `lute-skills-creator` | 4 | 17 | `planned_not_executed` |
| `kee-knowledge-similarity-analyzer` | 4 | 9 | `planned_not_executed` |

## 4. Gate Issues

- 未发现采集清单阻断项。

## 5. 推荐质量门禁

```bash
python3 layout/scripts/plan_l3_readonly_evidence_collection.py --root . --batch-id local-assets-batch1 --strict
python3 layout/scripts/plan_production_readonly_evidence.py --root . --strict
python3 -m pytest tests/layout
```

该门禁只验证采集清单完整性；不替代真实只读证据包生成，也不授权任何 live action。
