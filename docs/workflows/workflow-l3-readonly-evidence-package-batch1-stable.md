---
title: L3 本地只读证据包 Batch 1
doc_type: workflow
module: skills-governance
topic: l3-readonly-evidence-package-batch1
status: stable
created: 2026-06-13
updated: 2026-06-13
owner: self
source: human+ai
---

# L3 本地只读证据包 Batch 1

## 1. 证据边界

本证据包由 `layout/scripts/collect_l3_readonly_evidence_package.py` 读取仓库本地文件生成。

证据等级：`L3-production-read-only`，范围：`repository-local artifacts only`。

本证据包只证明列出的 repository-local artifacts 在指定 commit 下可读且 checksum 可复核；不证明外部生产系统、客户数据、平台账号、审批授权或 live side effect。

## 2. 汇总指标

- Repository commit: `1c5dfefded241411af604e64d39b2d1b66466d9f`
- Selected skills: 8
- Artifact count: 115
- Required artifacts: 32
- Optional artifacts: 83
- Network access required: `False`
- External system read performed: `False`
- Live side effect performed: `False`
- Package content policy: `manifest-only; source file contents are not embedded`
- Blocking issues: 0
- Strict gate status: pass

## 3. Skill Packages

| Skill | Artifacts | Required | Optional | Evidence Grade |
|---|---:|---:|---:|---|
| `kee-semantic-bucketer` | 12 | 4 | 8 | `L3-production-read-only` |
| `kee-semantic-density-analyzer` | 13 | 4 | 9 | `L3-production-read-only` |
| `lute-skills-eval` | 16 | 4 | 12 | `L3-production-read-only` |
| `kee-mece-knowledge-extractor` | 13 | 4 | 9 | `L3-production-read-only` |
| `kee-semantic-document-chunker` | 13 | 4 | 9 | `L3-production-read-only` |
| `lute-skills-creator` | 21 | 4 | 17 | `L3-production-read-only` |
| `lute-skills-doctor` | 14 | 4 | 10 | `L3-production-read-only` |
| `kee-knowledge-similarity-analyzer` | 13 | 4 | 9 | `L3-production-read-only` |

## 4. Gate Issues

- 未发现本地只读证据包阻断项。

## 5. 推荐质量门禁

```bash
python3 layout/scripts/validate_l3_readonly_evidence_package.py --root . --strict
python3 layout/scripts/collect_l3_readonly_evidence_package.py --root . --strict
python3 layout/scripts/plan_l3_readonly_evidence_collection.py --root . --strict
python3 -m pytest tests/layout
```

该门禁只验证 repository-local read-only evidence package；不授权任何外部读取或 live action。
