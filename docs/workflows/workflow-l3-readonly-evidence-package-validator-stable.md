---
title: L3 本地只读证据包校验报告
doc_type: workflow
module: skills-governance
topic: l3-readonly-evidence-package-validator
status: stable
created: 2026-06-13
updated: 2026-06-13
owner: self
source: human+ai
---

# L3 本地只读证据包校验报告

## 1. 证据边界

本报告由 `layout/scripts/validate_l3_readonly_evidence_package.py` 读取仓库本地证据包和本地 artifact 生成。

校验范围：`repository-local manifest/schema/checksum/frontmatter gate`。

被校验证据等级：`L3-production-read-only`，范围：`repository-local artifacts only`。

本报告只证明指定 evidence package 的 schema、manifest-only 策略、frontmatter、artifact 存在性、size 和 sha256 在当前仓库可复核；不证明外部生产系统、客户数据、平台账号、审批授权或 live side effect。

## 2. 汇总指标

- Evidence package JSON: `docs/workflows/workflow-l3-readonly-evidence-package-batch1-data-stable.json`
- Evidence package Markdown: `docs/workflows/workflow-l3-readonly-evidence-package-batch1-stable.md`
- Evidence package schema: `2026-06-13.readonly-evidence-package.v1`
- Evidence package commit: `1c5dfefded241411af604e64d39b2d1b66466d9f`
- Selected skills: 8
- Artifact count: 115
- Checked artifacts: 115
- Required artifacts: 32
- Optional artifacts: 83
- Markdown frontmatter validated: `True`
- Network access required: `False`
- External system read performed: `False`
- Live side effect performed: `False`
- Schema issues: 0
- Checksum issues: 0
- Missing artifacts: 0
- Side effect issues: 0
- Content policy issues: 0
- Strict gate status: pass

## 3. Gate Issues

- 未发现 L3 本地只读证据包校验问题。

## 4. 推荐质量门禁

```bash
python3 layout/scripts/validate_l3_readonly_evidence_package.py --root . --strict
python3 layout/scripts/collect_l3_readonly_evidence_package.py --root . --strict
python3 -m pytest tests/layout
```

该门禁只验证 repository-local read-only evidence package；不授权任何外部读取或 live action。
