---
title: 准入台账分域声明与持久 DB 脱敏规则（WP-11）
doc_type: architecture
module: governance
topic: admission-ledger-domain
status: draft
created: 2026-12-20
updated: 2026-12-20
owner: self
source: ai
---

# 准入台账分域声明与持久 DB 脱敏规则

> 对齐 WP-11「台账分域声明 + 持久 DB 归属与脱敏规则书面确定」。机器可读声明同时写入
> `docs/api/workflow-runtime-state-mapping-v1.json` 的 `ledger_domain` 字段。

## 1. 台账分域

| 域 | 归属 | 本仓是否写入 |
|---|---|---|
| 供给侧技术台账（`skill_submissions` / `skill_revisions` / `skill_gate_runs` / `skill_rule_ledgers` / `skill_routing_cases` / `workflow_runs` / `jobs`） | 本仓本地运行态 DB | **是（唯一）** |
| 企业职责胜任三实体 `CompetencyEvidence`（`DutySlot` / `CapabilityCandidate` / `CompetencyEvidence`） | Sage 企业控制面（独立物理分域） | **否，绝不镜像** |
| 云端供给准入凭证台账（Sage-2.0 `desktop_governance.0002_ud04_capability_ledger` 三张 Append-Only 表） | Sage-2.0 / 企业治理域 | **否，绝不写入** |

本仓台账仅证明「供给侧技术自测留痕」，不折算为企业胜任、经营结果或 M3/M4 证据。

## 2. 持久 DB 归属

- 文件：`data/lute_starlink.db`（`.gitignore` 的 `data/*.db` 规则命中，**不入仓**）。
- SQLite 为本地运行态存储，由本机 `scripts/run_admission_trace.py` 写入；CI checkout 无此文件，
  `scripts/verify_admission_ledger.py` 显式 `SKIP` 并打印原因，不视为通过。
- Schema 变更走 `src/backend/alembic/` Expand-Only 迁移链（只增表/增列，带安全默认值）。

## 3. 脱敏规则（避免候选品牌词进入留痕）

1. `run_admission_trace.py` 使用**合成候选技能**（`admission-trace-voice-audit`，无真实品牌/客户词）
   跑通六道门禁，确保留痕不含候选品牌名。
2. 任何导入的候选内容先经 `batch_refinery.sanitize_private_context` 清洗路径/域名/联系方式；
   不把真实客户 ASIN、卖家店铺名、私有域名写进台账文本。
3. 规则账本的 `rule_text` / `evidence` 不得粘贴含品牌的原始摘录；需要引用时改写为约束表述。
4. 校验器 fail-closed：规则账本出现 `UNRESOLVED`、无理由 `DROPPED`、或 `REWRITTEN` 丢失
   原规则约束标记（必须/禁止/不得/数字阈值等）即失败（`app/services/rule_ledger.py`）。
5. 越域写入（写 `CompetencyEvidence` 或 0002 云端表）属于契约违约，任何脚本不得实现。

## 4. 冻结三元组

每条 `skill_gate_runs.metrics_json.frozen_basis` 记录被测基线：
`sage_commit = d8b04e2`（Sage.app / Sanbao 基线）、`store_commit = abc5ce6`（Sage-2.0 基线）、
`wf_catalog_sha256 = <market_catalog.json catalog_sha256>`。
