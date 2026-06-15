---
title: L3 本地只读证据包 Batch 2
doc_type: workflow
module: skills-governance
topic: l3-readonly-evidence-package-batch2
status: stable
created: 2026-06-13
updated: 2026-06-13
owner: self
source: human+ai
---

# L3 本地只读证据包 Batch 2

## 1. 证据边界

本证据包由 `layout/scripts/collect_l3_readonly_evidence_package.py` 读取仓库本地文件生成。

证据等级：`L3-production-read-only`，范围：`repository-local artifacts only`。

本证据包执行 Batch 2 采集清单中的非 `kee-/lute-skills-` 本地只读候选；只读取 repository-local artifacts，不读取用户提供的平台导出、生产账号、客户数据或外部系统。本证据包只证明列出的 repository-local artifacts 在指定 commit 下可读且 checksum 可复核；不证明外部生产系统、客户数据、平台账号、审批授权或 live side effect。

## 2. 汇总指标

- Batch ID: `local-assets-batch2`
- Repository commit: `e3e29a02731dd767969f8708b385649f4ac4cded`
- Selected skills: 2
- Artifact count: 20
- Required artifacts: 8
- Optional artifacts: 12
- Network access required: `False`
- External system read performed: `False`
- Live side effect performed: `False`
- Package content policy: `manifest-only; source file contents are not embedded`
- Blocking issues: 0
- Strict gate status: pass

## 3. Batch 2 Skill Packages

| Skill | Artifacts | Required | Optional | Evidence Grade |
|---|---:|---:|---:|---|
| `bm-brand-voice-extractor` | 10 | 4 | 6 | `L3-production-read-only` |
| `cbec-category-sourcing-report` | 10 | 4 | 6 | `L3-production-read-only` |

## 4. Gate Issues

- 未发现本地只读证据包阻断项。

## 5. 推荐质量门禁

```bash
python3 layout/scripts/validate_l3_readonly_evidence_package.py --root . --package docs/workflows/workflow-l3-readonly-evidence-package-batch2-data-stable.json --package-md docs/workflows/workflow-l3-readonly-evidence-package-batch2-stable.md --strict
python3 layout/scripts/collect_l3_readonly_evidence_package.py --root . --batch-id local-assets-batch2 --strict
python3 layout/scripts/plan_l3_readonly_evidence_collection.py --root . --batch-id local-assets-batch2 --strict
python3 -m pytest tests/layout
```

该门禁只验证 repository-local read-only evidence package；不授权任何外部读取或 live action。
