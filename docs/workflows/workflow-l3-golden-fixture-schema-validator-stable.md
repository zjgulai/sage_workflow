---
title: Golden Fixture Schema 全局门禁
doc_type: workflow
module: skills-governance
topic: golden-fixture-schema-validator
status: stable
created: 2026-06-12
updated: 2026-06-12
owner: self
source: human+ai
---

# Golden Fixture Schema 全局门禁

## 1. 证据边界

本门禁是 L3+ 治理步骤。它不新增案例批次，而是把 81 个 `golden-fixture.json` 的结构完整性、路径绑定和证据边界从分散 case regression 提升为全局脚本门禁。

证据等级仍为 `L2-fixture-or-dry-run`。

本门禁证明：

- `skills/*/tests/cases/*/golden-fixture.json` 可以被统一扫描。
- 每个 fixture 的 `skill` 与目录 skill 绑定，`case_slug` 与案例目录绑定。
- 每个 fixture 固定 `schema_version`、`contract_type`、`evidence_grade`、`required_output_fields`、`failure_modes`、`forbidden_claims` 和 `evidence_boundary`。
- 每个 fixture 必须声明 `contract_rules` 或 `threshold_rules`，允许已有合法变体继续使用 `metric_formulas`、`schema_requirements` 或 `routing_sequence`。
- `evidence_grade` 必须保持为 `L2-fixture-or-dry-run`，防止 fixture 被误晋升为生产只读、授权 live 或客户证据。

本门禁不证明：

- 生产只读证据已经采集。
- 外部平台、客户系统、广告账户、物流系统、CMS、ERP、CRM 或知识库已被真实读取。
- 任何 live side effect、发布、发送、改价、订舱、库存调整、恢复、审批、PO 创建或生产写入已经发生。

## 2. 门禁入口

脚本：

```bash
python3 layout/scripts/validate_golden_fixtures.py --root . --strict
```

JSON 摘要：

```bash
python3 layout/scripts/validate_golden_fixtures.py --root . --strict --json
```

Markdown 报告：

```bash
python3 layout/scripts/validate_golden_fixtures.py --root . --frontmatter --output docs/workflows/workflow-golden-fixture-schema-report-stable.md
```

说明：报告生成命令只在需要刷新正式报告时使用，不作为每次提交的必要产物。

## 3. 当前基线

当前基线结果：

| 指标 | 数量 |
|---|---:|
| Total skills | 81 |
| Case directories | 81 |
| Golden fixtures | 81 |
| Valid fixtures | 81 |
| Schema issues | 0 |
| Strict gate status | pass |

layout 单测新增 4 个 validator 测试，覆盖：

- repo-style fixture 通过。
- 缺失 `golden-fixture.json` 被阻断。
- invalid JSON 被阻断。
- schema drift、路径错配、证据等级误晋升、禁止声明措辞缺失和 evidence boundary 过度声明被阻断。

验证结果：`37 passed`。

## 4. 推荐提交前门禁

Skill 案例资产提交前运行：

```bash
python3 layout/scripts/validate_golden_fixtures.py --root . --strict
python3 layout/scripts/audit_skill_case_coverage.py --root . --strict
python3 layout/scripts/audit_skill_document_debt.py --root . --strict
python3 -m pytest tests/layout
```

全量治理提交继续运行：

```bash
python3 -m pytest $(find skills -path '*/tests/test_*.py' -type f | sort) -q
python3 layout/scripts/validate_graph_consistency.py
python3 layout/scripts/sync_skills.py --dry-run
python3 layout/scripts/sync_master_index.py --dry-run
git diff --check
```

## 5. 下一步

下一步不应继续扩容 fixture。更高价值路径是生产只读证据采集计划：

- 先定义可读不可写的数据源和目录范围。
- 为每类生产只读探测建立最小证据字段。
- 明确哪些 skill 仍只能停留在 `L2-fixture-or-dry-run`，哪些可以通过只读探测提升到 `L3-production-read-only`。
- 将所有需要外部授权或可能产生 side effect 的动作留在独立 `L4-authorized-live` 台账，不混入 fixture 门禁。
