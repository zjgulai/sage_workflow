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

本清单是 L3+ 治理步骤。它只规划低风险本地资产采集，不执行采集，不连接外部系统，不读取生产账号，不产生 live side effect。

当前证据等级仍为 `L2-fixture-or-dry-run`。完成本清单前，不得将任何对象声明为 `L3-production-read-only`。

本清单证明：

- 从 56 个 `l3_candidate_readonly` 中筛出 8 个低风险本地知识工程/Skill 治理对象。
- 8 个对象均只依赖本地仓库资产，不依赖用户平台导出或外部生产账号。
- 每个对象都有待采集的 required source paths、optional source paths、minimum evidence fields、required checks 和 prohibited actions。
- 清单保持 `collection_status=planned_not_executed`。
- 脚本输出明确标记 `network_access_required=False`、`external_system_read_performed=False`、`live_side_effect_performed=False`。

本清单不证明：

- 本地只读证据包已经生成。
- 任何 Skill 已经晋升为 `L3-production-read-only`。
- 外部平台、生产系统、客户数据、广告账户、物流系统、CMS、ERP、CRM、BI 或知识库已经被真实读取。
- 任何发送、发布、改价、订舱、库存调整、供应商批准、PO 创建、文件恢复、审批或生产写入已经发生。

## 2. 门禁入口

脚本：

```bash
python3 layout/scripts/plan_l3_readonly_evidence_collection.py --root . --strict
```

JSON 摘要：

```bash
python3 layout/scripts/plan_l3_readonly_evidence_collection.py --root . --strict --json
```

Markdown 报告：

```bash
python3 layout/scripts/plan_l3_readonly_evidence_collection.py --root . --frontmatter --output docs/workflows/workflow-l3-readonly-evidence-collection-report-batch1-stable.md
```

说明：Markdown 报告生成命令只在需要刷新正式报告时使用，不作为每次提交的必要产物。

## 3. 当前 Batch

当前基线结果：

| 指标 | 数量 |
|---|---:|
| Source L3 candidates | 56 |
| Local low-risk candidates | 8 |
| Selected skills | 8 |
| Blocking issues | 0 |
| Strict gate status | pass |
| Collection mode | plan-only |
| Network access required | False |
| External system read performed | False |
| Live side effect performed | False |

Batch 1 覆盖对象：

| Skill | Risk Profile |
|---|---|
| `kee-semantic-bucketer` | 本地 case、layout、knowledge 资产；无检测到 live action |
| `kee-semantic-density-analyzer` | 本地 case、layout、knowledge 资产；无检测到 live action |
| `lute-skills-eval` | 本地 skill/case/schema 资产；无检测到 live action |
| `kee-mece-knowledge-extractor` | 本地知识抽取资产；生产写入被显式禁止 |
| `kee-semantic-document-chunker` | 本地文档切分资产；生产写入被显式禁止 |
| `lute-skills-creator` | 本地 skill 创建案例资产；发布/CMS 变更被显式禁止 |
| `lute-skills-doctor` | 本地 skill 诊断资产；审批边界被显式禁止 |
| `kee-knowledge-similarity-analyzer` | 本地相似度案例资产；审批和发布边界被显式禁止 |

## 4. 采集字段

后续真正执行本地只读证据采集时，每个 artifact 至少记录：

- `skill`
- `source_path`
- `evidence_type`
- `collected_at`
- `collector`
- `repository_commit`
- `sha256`
- `side_effect_confirmed_false`
- `evidence_grade_label`

采集后也只能声明“repository-local L3 read-only evidence”，不得声明生产系统、客户数据、外部平台或 live side effect 证据。

## 5. 本轮修正

本轮同时修正 `plan_production_readonly_evidence.py` 的 marker 匹配规则：只读来源 marker 改为词边界匹配，避免 `bi` 误命中 `compatibility`、`business` 或 `ability`，从源头降低证据来源误判。

layout 单测新增 4 个采集清单测试，并新增 1 个 marker 词边界回归测试。当前验证结果：`45 passed`。

## 6. 推荐提交前门禁

```bash
python3 layout/scripts/plan_l3_readonly_evidence_collection.py --root . --strict
python3 layout/scripts/plan_production_readonly_evidence.py --root . --strict
python3 layout/scripts/validate_golden_fixtures.py --root . --strict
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

## 7. 下一步

下一步才进入本地只读证据包生成。该步骤仍不得连接外部系统，只能读取本清单列出的本地 repository artifacts，并为每个 artifact 记录 checksum、commit 和 side-effect false 证明。
