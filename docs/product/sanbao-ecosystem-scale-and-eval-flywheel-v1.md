---
title: Sanbao 生态百倍价值跃迁方案（批量供给 × xpert L2 考场 × 双向装配 × 全量强契约）
doc_type: spec
module: lifecycle
topic: sanbao-ecosystem-scale-flywheel
status: active
created: 2026-12-07
updated: 2026-12-07
owner: self
source: ADR-0005
---

# Spec: Sanbao 生态百倍价值跃迁方案

> 架构依据：`docs/adr/ADR-0005-sanbao-ecosystem-scale-and-eval-flywheel.md`
> 追踪入口：GitHub Spec #31 · Tickets #32–#37（`docs/plans/sanbao-ecosystem-scale-tickets.md`）
> 约束声明：**本阶段当前只落盘规划、Spec、Tickets 与 ADR，不修改任何现有业务代码。**

---

## Problem Statement

随着 `ADR-0004` 外部 Skill 精炼工作台与 Sanbao Market V1 分发管道上线，平台已经具备了「安全、可控、零成本合规编译」的基础设施。然而，要让整个平台对 `zjgulai/Sanbao` 产品的商业价值实现 **100 倍跃迁**，当前仍存在四大制约瓶：

1. **货架规模与岗位覆盖不足**：正式池目前仅 `81` 个技能，而 `sanbao-alignment.json` 中有 `211` 个已确定源的待物化技能（`92 governed + 119 resolved`）、`82` 个待优选多版本技能，以及本机约 `13` 个高频自创项目技能未入库；`53` 位数字员工中仍有 `14` 位没有任何可安装技能。
2. **766 个 xpert 考卷价值未释放**：仓库内 `766` 个带真实任务输入、附件、7 维评分标准和黄金交付物的 `xpert` 资产仅停留在静态展示层，没有被精炼工作台用作 L2 自动化评测考场。
3. **Sanbao 客户端缺少「专家套装 + 依赖连接器 + 热更新」协议**：Sanbao 用户目前只能逐个浏览并安装单条 `SKILL.md`，不知道某技能依赖哪些 MCP 连接器、无法一键安装整位数字员工的全部技能，也无法感知市场已发布的新版本。
4. **可执行技能 S5 安全契约覆盖率仅 5%（4/81）**：`68` 个带 `scripts/` 的正式技能缺少 `input_schema`/`output_schema` 与显式 `runtime` 权限策略，限制了 Sanbao 与后端引擎的安全自治调度。

---

## Solution

以精炼工作台（`ADR-0004`）和市场编译器（`market_compiler.py`）为底座，推进四大高杠杆工程包（P5–P8），形成 **「高密度供给 → 真实考卷验证 → Sanbao 双向装配 → 强契约安全执行」** 的生态飞轮：

```text
  [Sanbao 211+82 队列 & Tier A 13 实战技能]
                     │  (B1: 批量精炼预检 + 多版本智能择优)
                     ▼
        [250+ 合规技能池 & 53/53 专家零空窗]
                     │  (B2: 766 xpert 考卷驱动 L2 轻量对比评测)
                     ▼
     [带真实业务增益证据 + S5 强契约的可信技能网]
                     │  (B3: Market V2+ 专家套装/MCP依赖/热更新协议)
                     ▼
    [Sanbao 桌面端一键武装数字员工 & 实战坑点回流]
```

---

## User Stories

1. As a platform operator, I want a batch refinery runner that ingests `governed` and `resolved` skills from `sanbao-alignment.json` plus local Tier A self-authored skills through G1–G5 gates automatically, so that 200+ validated skills reach Sanbao in days instead of months.
2. As a curator resolving the 82 `ambiguous` multi-version skills, I want an automated comparison score (Doctor score + rule richness + bundle integrity + file diff summary) in the workbench, so that I can pick the canonical winner in one click without manually inspecting 200+ directories.
3. As a skill architect, I want all 53 Sanbao digital employees (including `MGT-001..003` and the 14 currently empty `AGT-*` roles) to have at least 2–5 installable, verified skills in `presets/preset-skills.json`, so that every role in Sanbao Desktop is immediately operational.
4. As an evaluation engineer, I want the refinery workbench's L2 evaluation engine to auto-assemble compact exam packs from the 766 `xpert-skills/` evidence packs (including hard-negative cross-scenario tasks), so that every new or updated skill proves real task improvement before promotion.
5. As a cost-conscious maintainer, I want the L2 evaluation harness to split judge rubrics into lightweight single-dimension checks with fingerprint caching (`skill_sha256 + task_id + model`) and hard USD caps, so that structured-output retry overruns are structurally impossible.
6. As a Sanbao Desktop user, I want each skill in `/api/market/v1/skills.json` to declare `required_connectors` (e.g., `ali1688`, `feishu`, `amazon-sp-api`), `recommended_experts`, and semantic `changelog`, so that I know immediately what tools and roles a skill requires.
7. As a Sanbao Desktop user, I want an endpoint (`GET /api/market/v1/experts/{expert_id}/bundle.json`) and a batch update-check endpoint (`POST /api/market/v1/check-updates`), so that I can arm an entire digital employee in one click and keep installed skills up to date.
8. As a security & runtime engineer, I want all executable skills with `core.py`/`run.py` entrypoints to carry explicit `runtime` policies and `typed` JSON Schemas verified by deterministic contract tests, so that `SkillRunner` and Sanbao execute tools with zero `default_fail_closed` guesswork.
9. As a routing engineer, I want the lexical + contextual routing benchmark to scale smoothly from 81 to 250+ skills while maintaining `hit@1 >= 94%` and adding an expert-role-scoped routing mode (`expert_id` prior), so that adding 200 new skills never degrades precision.
10. As a product owner, I want `/diagnostic` and `/market` to surface each skill's L2 evidence badge, `required_connectors`, version changelog, and `53/53` expert readiness coverage, so that Sanbao marketplace trust is backed by verifiable engineering facts.

---

## Implementation Decisions

### 1. 批量精炼与多版本择优引擎（Batch Refinery & Ambiguity Resolver）

- **零成本批处理先行**：复用 `refinery_service` 与 `security_spector` / `quality_doctor`，新增可断点恢复的批量精炼管道，支持 `--batch-limit`、`--source governed|resolved|tier-a` 与幂等跳过已存在/已入库项。
- **82 项 `ambiguous` 智能排位**：对同名多版本候选计算综合得分（Doctor 六维分 50% + 定量规则密度 20% + 文件结构完整度 15% + 无宿主泄漏加分 15%），并生成并排 Diff 摘要供工作台快速裁决。
- **私域信息强制脱敏**：针对本机 Tier A 项目技能（如 `superset-ops`、`mkt53-*`、`xpert-wave-runner`），G2 扫描器强制阻断任何内网 IP、服务器路径、SSH 别名与内部业务标识，必须参数化脱敏后才允许入库。

### 2. xpert 766 考卷驱动的 L2 自动化考场（Evidence-Pack Eval Harness）

- **考卷索引映射**：建立 `scenario_key (a-market..h-enable)` 与 `xpert-skills` `s2/s3` 的轻量精选考卷池（每个家族精选 `3–5` 个输入紧凑、判据清晰的标杆 `tid` + `1` 个跨家族 hard-negative）。
- **抗重试轻量判者契约**：汲取此前 v2 评测 retry 超支教训，L2 判者不再一次吐出超大嵌套 JSON，而是拆分为「单维二元/三值判定 + 短理由（`< 200` tokens）」，并强制以 `sha256(skill_md + compiled_prompt + model)` 做本地结果缓存，避免同一修订重复计费。

### 3. Sanbao Market V2+ 双向装配与热更新协议

- **向后兼容扩展 `/api/market/v1/skills.json`**：保留全部既有 V1 字段，新增可选元数据字段：`required_connectors`（字符串数组）、`recommended_experts`（`AGT-XXX` 数组）、`eval_badge`（`L1/L2/L3` 与验证日期）、`changelog` 与 `min_sanbao_version`。
- **新增专家套装与更新检查端点**：
  - `GET /api/market/v1/experts/{expert_id}/bundle.json`：返回该数字员工的 `SOUL` 摘要、全部已编译技能包引用及所需 MCP 连接器并集。
  - `POST /api/market/v1/check-updates`：接收客户端本地 `{skill_id: version_or_sha}` 映射，返回可升级列表与变更摘要。

### 4. S5 强契约全覆盖与专家先验路由（Expert-Scoped BM25）

- **分批契约化**：按领域将剩余 `68` 个带脚本入口的正式技能分批补齐 `input_schema`/`output_schema`、显式 `runtime` 声明与 `tests/test_contract.py`（测试内全阻断真实网络调用）。
- **专家先验路由**：在 `skills/_shared/bm25_search.py` 与 `/api/chat/route-intent` 中增加可选 `expert_id` 上下文过滤/加权，使 Sanbao 在选定数字员工对话时优先检索该岗位的归位技能，解决 250+ 技能规模下的跨岗重名歧义。

---

## Testing Decisions

- **验证接缝 1（批量编译与路由扩容门禁）**：在 `scripts/gate.py` 中校验 250+ 技能全部满足 Sanbao `60K` / `<=16` 文件 / 零 `DSH` 泄漏边界，且全库扩充后的 `route_bench.py --gate` 维持 `0 REGRESS`。
- **验证接缝 2（S5 契约与执行测试）**：每个补齐契约的技能附带 `test_contract.py`（无网络调用替身测试），确保 `SkillRunner` 在 `enforce_registry=True` 下 100% 放行合法输入并拦截越权/非法输入。
- **验证接缝 3（Market V2+ 协议与前端 E2E）**：Pytest 校验 `check-updates` 与 `experts/{id}/bundle.json` 协议形状；Playwright 冒烟验证新展示的 MCP 依赖标签、L2 徽章与专家套装视图正常渲染。

---

## Out of Scope

- 不修改 `zjgulai/Sanbao` 桌面端源码本身（市场协议保持 100% 向后兼容 V1，新字段为渐进增强）。
- 不采购或绕过需要商业法务授权的外部爬虫数据（Amazon/Reddit/YouTube 实采继续遵循既有 S2 边界）。
- 不在本规划阶段改动任何现有仓库代码文件。

---

## Further Notes

- 建议按 `B1 (批量供给) -> B2 (路由扩容 & 专家装配) -> B3 (xpert L2 考场) -> B4 (Market V2+ 协议) -> B5 (S5 全量强契约)` 顺序分波次推进，每波次独立验收、独立发布至 `workflow.sagegogo.com`。
