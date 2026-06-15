---
title: 生产只读证据采集预案
doc_type: workflow
module: skills-governance
topic: production-readonly-evidence-plan
status: stable
created: 2026-06-13
updated: 2026-06-13
owner: self
source: human+ai
---

# 生产只读证据采集预案

## 1. 证据边界

本预案由 `layout/scripts/plan_production_readonly_evidence.py` 读取仓库本地文件生成。

当前证据等级：`L2-fixture-or-dry-run`。

本预案只做分类和后续证据路径规划；不连接外部系统，不读取生产账号，不发送、不发布、不改价、不订舱、不写库、不恢复文件，也不创建任何 live side effect。

## 2. 汇总指标

- Total skills: 76
- Classified skills: 76
- Mutation mode: `plan-only`
- Network access required: `False`
- External system read performed: `False`
- Live side effect performed: `False`
- Blocking issues: 0
- Strict gate status: pass

## 3. 分类统计

| Category | Count |
|---|---:|
| `l3_candidate_readonly` | 49 |
| `l2_fixture_only` | 11 |
| `l4_requires_authorization` | 16 |

## 4. Gate Issues

- 未发现只读证据预案阻断项。

## 5. 推荐质量门禁

```bash
python3 layout/scripts/plan_production_readonly_evidence.py --root . --strict
python3 layout/scripts/validate_golden_fixtures.py --root . --strict
python3 -m pytest tests/layout
```

该门禁只验证预案完整性；不替代真实生产只读探测，也不授权任何 live action。
