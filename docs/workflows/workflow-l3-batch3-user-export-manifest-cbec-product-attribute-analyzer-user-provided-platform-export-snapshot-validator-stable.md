---
title: L3 Batch 3 用户提供导出 Manifest 门禁报告
doc_type: workflow
module: skills-governance
topic: l3-batch3-user-export-manifest-validator
status: stable
created: 2026-06-13
updated: 2026-06-13
owner: self
source: human+ai
---

# L3 Batch 3 用户提供导出 Manifest 门禁报告

## 1. 证据边界

本报告由 `layout/scripts/validate_l3_batch3_user_export_manifest.py` 读取 manifest JSON 生成。

验证范围：`user-provided redacted export manifest-only gate`。

当前证据等级：`L2-fixture-or-dry-run`。

该门禁只验证 manifest 结构、安全声明、候选池匹配和脱敏承诺；不读取导出文件正文，不连接外部系统，不证明生产读取、客户授权或 live side effect。

## 2. 汇总指标

- Validated manifest: `tmp/outputs/tmp-user-provided-manifest-cbec-product-attribute-analyzer-user_provided_platform_export_snapshot-20260614-01.json`
- Validation mode: `real-manifest`
- Allow template: `False`
- Manifest template mode: `False`
- Manifest skill: `cbec-product-attribute-analyzer`
- Manifest source type: `user_provided_platform_export_snapshot`
- Candidate pool match: `True`
- Source type allowed for skill: `True`
- Network access required: `False`
- External system read performed: `False`
- Live side effect performed: `False`
- Source file content read: `False`
- Required key issues: 0
- Schema issues: 0
- Template placeholder issues: 0
- Strategy issues: 0
- Safety flag issues: 0
- Forbidden content issues: 0
- Blocking issues: 0
- Strict gate status: pass

## 3. Gate Issues

- 未发现用户提供导出 manifest 阻断项。

## 4. 推荐质量门禁

```bash
python3 layout/scripts/validate_l3_batch3_user_export_manifest.py --root . --manifest tmp/outputs/tmp-user-provided-manifest-cbec-product-attribute-analyzer-user_provided_platform_export_snapshot-20260614-01.json --strict
python3 layout/scripts/plan_l3_batch3_candidate_strategy.py --root . --strict
python3 -m pytest tests/layout
```

通过该门禁只代表 manifest 形状和安全声明可接受；真实脱敏导出文件仍需单独 evidence package 才能支持 L3 声明。
