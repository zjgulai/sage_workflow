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

本预案是 L3+ 治理步骤。它只建立生产只读证据的分类地图，不执行生产读取，不连接外部系统，不产生 live side effect。

当前证据等级仍为 `L2-fixture-or-dry-run`。

本预案证明：

- 81 个正式 Skill 均已被纳入生产只读证据规划。
- 每个 Skill 被归入 `l3_candidate_readonly`、`l2_fixture_only` 或 `l4_requires_authorization`。
- 脚本输出明确标记 `mutation_mode=plan-only`。
- 脚本输出明确标记 `network_access_required=False`、`external_system_read_performed=False`、`live_side_effect_performed=False`。
- 对可能涉及发送、发布、改价、订舱、库存、供应商、恢复、审批或写入的 Skill，继续保留授权阻断边界。

本预案不证明：

- 生产只读探测已经发生。
- 外部平台、客户系统、广告账户、物流系统、CMS、ERP、CRM、Search Console、BI、数据仓库或知识库已经被真实读取。
- 任何发送、发布、改价、订舱、库存调整、供应商批准、PO 创建、文件恢复、审批或生产写入已经发生。
- 任一 Skill 已经从 `L2-fixture-or-dry-run` 晋升到 `L3-production-read-only`。

## 2. 门禁入口

脚本：

```bash
python3 layout/scripts/plan_production_readonly_evidence.py --root . --strict
```

JSON 摘要：

```bash
python3 layout/scripts/plan_production_readonly_evidence.py --root . --strict --json
```

Markdown 报告：

```bash
python3 layout/scripts/plan_production_readonly_evidence.py --root . --frontmatter --output docs/workflows/workflow-production-readonly-evidence-report-stable.md
```

说明：Markdown 报告生成命令只在需要刷新正式报告时使用，不作为每次提交的必要产物。

## 3. 当前分类基线

当前基线结果：

| 分类 | 数量 | 含义 |
|---|---:|---|
| `l3_candidate_readonly` | 56 | 可在后续通过本地资产、用户提供的只读导出、只读查询结果或只读快照尝试提升到 L3 |
| `l2_fixture_only` | 11 | 当前输出偏创意、策略、生成或主观评审，只读事实不能直接证明结果成立 |
| `l4_requires_authorization` | 14 | 涉及发送、发布、改价、订舱、库存、供应商、恢复、审批、广告账户或写入风险，必须进入授权 live 台账 |

全局指标：

| 指标 | 数量 |
|---|---:|
| Total skills | 81 |
| Classified skills | 81 |
| Blocking issues | 0 |
| Strict gate status | pass |
| Network access required | False |
| External system read performed | False |
| Live side effect performed | False |

layout 单测新增 plan-only 测试，覆盖：

- 三类分类均可被识别。
- 预案输出保持 `plan-only`。
- 脚本不要求网络、不执行外部读取、不产生 live side effect。
- 缺失 golden fixture context 时 strict gate 失败。
- Markdown 报告带正式 frontmatter。
- marker 匹配使用词边界，避免 `bi` 误命中 `compatibility`、`business` 或 `ability`。

当前验证结果：`45 passed`。

## 4. 分类规则

`l3_candidate_readonly` 的后续晋升条件：

- 明确只读来源文件或本地仓库证据路径。
- 证据快照包含 source path、timestamp 和 owner-provided provenance。
- 不发生 write、send、publish、price、booking、restore、approval 或 platform mutation。
- 结果只标记为 `L3-production-read-only`，不暗示已授权或已产生 side effect。

`l2_fixture_only` 的保留条件：

- 继续保留 `L2-fixture-or-dry-run` 标签。
- 可另行收集用户 review、rubric 或人工验收记录，但不把主观输出提升为生产证据。
- 不用 fixture 或模拟结果声明客户收益、真实审批、真实市场表现或生产准备就绪。

`l4_requires_authorization` 的阻断条件：

- L3 阶段不得执行 live action。
- 可采集只读 preflight 证据，但不得发送、发布、改价、订舱、写库、恢复、审批或变更平台状态。
- L4 必须有显式用户授权、执行日志、回滚/停止条件和独立台账。

## 5. 推荐提交前门禁

```bash
python3 layout/scripts/plan_production_readonly_evidence.py --root . --strict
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

## 6. 下一步

下一步应从 `l3_candidate_readonly` 中选择一个低风险批次，生成只读证据采集清单。该清单只允许引用本地仓库资产或用户提供的只读导出文件，不允许直接连接外部生产系统。
