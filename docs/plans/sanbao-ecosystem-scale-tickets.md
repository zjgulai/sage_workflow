---
title: Sanbao 生态百倍价值跃迁 — 垂直切片 Tickets
doc_type: plan
module: lifecycle
topic: sanbao-ecosystem-scale-tickets
status: superseded
created: 2026-12-07
updated: 2026-12-14
owner: self
source: ADR-0005
---

# Sanbao 生态百倍价值跃迁 — Tracer-Bullet 垂直切片计划

> **收口注记（2026-12-14）**：S1–S6（#32–#37）对应能力已落地并经 12-11 批次发布验证（生产 feed 251 条在线，`eval_badge`/专家套装/`check-updates` 端点存活，GitHub 父 Spec #31 已随验收关闭）。本文保留为历史 tracker，不作为待办；后续输送平台工作见 `docs/plans/sanbao-delivery-v2-tickets.md`（T8–T11，ADR-0026）。

> 上游架构：`docs/adr/ADR-0005-sanbao-ecosystem-scale-and-eval-flywheel.md`
> 上游规格：`docs/product/sanbao-ecosystem-scale-and-eval-flywheel-v1.md`（GitHub Spec #31）
> 约束声明：**本计划当前仅作方案与 Tracker 落盘，暂不修改项目代码。**

## 依赖拓扑（Blocking DAG）

```text
S1 (批量精炼引擎 + 82 歧义自动择优评分器)
 └──▶ S2 (首批 100+ 高置信供给 + Tier A 脱敏入库 & 53/53 专家零空窗)
       ├──▶ S3 (专家先验路由 BM25 + 扩容后 1,200+ 用例零回归门禁)
       ├──▶ S4 (xpert 766 考卷精选组卷 + 抗重试预算锁 L2 自动化考场)
       └──▶ S5 (Sanbao Market V2+ 协议: MCP 连接器声明 / 专家套装 / 热更新检查)
             │
     [S3 + S4 + S5 汇合]
             ▼
            S6 (S5 强契约与显式 Runtime Policy 全量覆盖 + 市场可信徽章展示)
```

---

## Ticket 清单

| 编号 | Issue | 标题 | Blocked by | 端到端用户可见交付 |
|---|---|---|---|---|
| **S1** | `#32` | 批量精炼批处理引擎与 82 项多版本智能择优工作台 | None | 支持一键从 `sanbao-alignment` (`governed`/`resolved`) 批量导入预精炼并跑通 G1–G3；对 `82` 项 `ambiguous` 展示六维评分对比与一键择优裁决。 |
| **S2** | `#33` | 高净值批量供给入库（`81 -> 200+`）与 53/53 专家零空窗 | `#32` (S1) | 完成 `governed(92) + resolved(119)` 有效包与 `Tier A(13)` 脱敏入库，重编市场目录与 `presets/`，使全部 `53` 位 Sanbao 数字员工均具备可安装技能。 |
| **S3** | `#34` | 专家先验路由（Expert-Scoped BM25）与千级路由基准零回归门禁 | `#33` (S2) | 为新增技能补齐路由基准分片并支持按 `expert_id` 作用域检索，保证 200+ 技能规模下 `hit@1 >= 94%` 且存量零退化。 |
| **S4** | `#35` | xpert 766 考卷精选组卷引擎与抗重试 L2 自动化考场 | `#33` (S2) | 按 `a-market..h-enable` 八大家族从 `xpert-skills/` 精选标杆考卷 + hard-negative，接入精炼工作台运行拆分轻量判者 + 指纹缓存 + USD 硬熔断三臂对比。 |
| **S5** | `#36` | Sanbao Market V2+ 双向装配协议（MCP 依赖 / 专家套装 / 热更新） | `#33` (S2) | `/api/market/v1/skills.json` 输出 `required_connectors` 与 `changelog`；新增 `/experts/{id}/bundle.json` 与 `/check-updates` 并在 `/market` 展示。 |
| **S6** | `#37` | 68 个可执行技能 S5 强契约全覆盖与生产可信度闭环 | `#34`, `#35`, `#36` | 为全部带 `scripts/` 的正式技能补齐 `typed` I/O Schema、显式 `runtime` 策略与无网络合同测试，市场页展示实证等级与强策略徽章。 |
