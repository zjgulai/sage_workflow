---
title: L3 只读证据采集清单 Batch 2
doc_type: workflow
module: skills-governance
topic: l3-readonly-evidence-collection-batch2
status: stable
created: 2026-06-13
updated: 2026-06-13
owner: self
source: human+ai
---

# L3 只读证据采集清单 Batch 2

## 1. 证据边界

本清单由 `layout/scripts/plan_l3_readonly_evidence_collection.py` 读取仓库本地文件生成。

当前证据等级：`L2-fixture-or-dry-run`。

本清单只规划非 `kee-/lute-skills-` 的本地只读候选；候选必须完全来自 repository-local assets，不得依赖用户提供的平台导出、生产账号、客户数据或外部系统读取。不执行采集、不连接外部系统、不读取生产账号、不产生 live side effect。清单完成前，不得将对象声明为 L3。

## 2. 汇总指标

- Batch ID: `local-assets-batch2`
- Source L3 candidates: 49
- Eligible candidates: 2
- Excluded user-provided candidates: 37
- Excluded prefix candidates: 10
- Selected skills: 2
- Collection mode: `plan-only`
- Batch underfill allowed: `True`
- Network access required: `False`
- External system read performed: `False`
- Live side effect performed: `False`
- Blocking issues: 0
- Strict gate status: pass
- Selection policy: local-only l3_candidate_readonly entries outside kee-/lute-skills- prefixes; exclude user_provided sources, keep collection plan-only, and sort by live-action risk, skill-family priority, and skill name

## 3. Batch 2 Entries

| Skill | Required Paths | Optional Paths | Status |
|---|---:|---:|---|
| `bm-brand-voice-extractor` | 4 | 6 | `planned_not_executed` |
| `cbec-category-sourcing-report` | 4 | 6 | `planned_not_executed` |

## 4. Gate Issues

- 未发现采集清单阻断项。

## 5. 推荐质量门禁

```bash
python3 layout/scripts/plan_l3_readonly_evidence_collection.py --root . --batch-id local-assets-batch2 --strict
python3 layout/scripts/plan_production_readonly_evidence.py --root . --strict
python3 -m pytest tests/layout
```

该门禁只验证采集清单完整性；不替代真实只读证据包生成，也不授权任何 live action。
