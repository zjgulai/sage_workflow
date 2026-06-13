---
title: L3 本地只读证据包 Registry
doc_type: workflow
module: skills-governance
topic: l3-readonly-evidence-package-registry
status: stable
created: 2026-06-13
updated: 2026-06-13
owner: self
source: human+ai
---

# L3 本地只读证据包 Registry

## 1. 证据边界

本 registry 由 `layout/scripts/build_l3_readonly_evidence_registry.py` 读取仓库本地证据包生成，并逐包调用 `validate_l3_readonly_evidence_package.py` 校验。

Registry scope: `repository-local evidence package registry`。

证据等级：`L3-production-read-only`，范围：`repository-local artifacts only`。

证据边界：repository-local artifacts only; no external system read, customer data, platform account, approval record, or live side effect is proven。

本 registry 只登记 package manifest、checksum、validator 命令和计数；不嵌入源文件正文，不证明外部生产系统、客户数据、平台账号、审批授权或 live side effect。

## 2. 汇总指标

- Package count: 2
- Batch IDs: `local-assets-batch1, local-assets-batch2`
- Total selected skills: 10
- Total artifacts: 135
- Total checked artifacts: 135
- Total required artifacts: 40
- Total optional artifacts: 95
- Package validation issues: 0
- Blocking issues: 0
- Strict gate status: pass
- Registry content policy: `registry-only; source file contents are not embedded`

## 3. Packages

| Batch | JSON | Markdown | Skills | Artifacts | Checked | Validation |
|---|---|---|---:|---:|---:|---|
| `local-assets-batch1` | `docs/workflows/workflow-l3-readonly-evidence-package-batch1-data-stable.json` | `docs/workflows/workflow-l3-readonly-evidence-package-batch1-stable.md` | 8 | 115 | 115 | `pass` |
| `local-assets-batch2` | `docs/workflows/workflow-l3-readonly-evidence-package-batch2-data-stable.json` | `docs/workflows/workflow-l3-readonly-evidence-package-batch2-stable.md` | 2 | 20 | 20 | `pass` |

## 4. Validator Commands

- `local-assets-batch1`: `python3 layout/scripts/validate_l3_readonly_evidence_package.py --root . --package docs/workflows/workflow-l3-readonly-evidence-package-batch1-data-stable.json --package-md docs/workflows/workflow-l3-readonly-evidence-package-batch1-stable.md --strict`
- `local-assets-batch2`: `python3 layout/scripts/validate_l3_readonly_evidence_package.py --root . --package docs/workflows/workflow-l3-readonly-evidence-package-batch2-data-stable.json --package-md docs/workflows/workflow-l3-readonly-evidence-package-batch2-stable.md --strict`

## 5. Gate Issues

- 未发现 L3 本地只读证据包 registry 阻断项。

## 6. 推荐质量门禁

```bash
python3 layout/scripts/build_l3_readonly_evidence_registry.py --root . --strict
python3 layout/scripts/validate_l3_readonly_evidence_package.py --root . --strict
python3 layout/scripts/validate_l3_readonly_evidence_package.py --root . --package docs/workflows/workflow-l3-readonly-evidence-package-batch2-data-stable.json --package-md docs/workflows/workflow-l3-readonly-evidence-package-batch2-stable.md --strict
python3 -m pytest tests/layout
```

该门禁只验证 repository-local evidence package registry；不授权任何外部读取或 live action。
