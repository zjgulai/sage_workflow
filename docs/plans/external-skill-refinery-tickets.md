---
title: 外部 Skill 精炼工作台与 Sanbao 上线管道 — 垂直切片 Tickets
doc_type: plan
module: lifecycle
topic: external-skill-refinery-tickets
status: superseded
created: 2026-12-06
updated: 2026-12-14
owner: self
source: ADR-0004
---

# 外部 Skill 精炼工作台 — Tracer-Bullet 垂直切片计划

> **收口注记（2026-12-14）**：T1–T7（#24–#30）已实现（精炼工作台六门禁管道上线，81→251 批量供给入库完成，`market_catalog.json` 与 `/api/market/v1/*` 全链路在线），本文保留为历史 tracker。新目标见 `docs/plans/sanbao-delivery-v2-tickets.md`（ADR-0026 双轨策略）。

> 上游架构：`docs/adr/ADR-0004-external-skill-refinery-workbench.md`
> 上游规格：`docs/product/external-skill-refinery-workbench-v1.md`（GitHub Spec #23）
> 切片原则：每张票均为贯穿「数据库迁移 + 后端 API + 前端界面 + 自动化契约测试」的端到端垂直切片，单票合入后全仓门禁保持 `100%` 绿灯。

## 依赖拓扑（Blocking DAG）

```text
T1 (Alembic 基线 + 多源收编舱 & 同源双胞胎分诊)
 └──▶ T2 (安全主权扫描器 + 六维结构医生门禁)
       ├──▶ T3 (精炼编辑器 + 双栏 Diff + 原子规则核销 + Sanbao 60K 实时预览)
       │     └──▶ T5 (L1/L2/L3 分级评测执行台 + 预算硬熔断器)
       └──▶ T4 (What-If 增量路由碰撞沙盒: 81+1 全库零回归仿真)
             │
   [T3 + T4 + T5 汇合]
             ▼
            T6 (六门禁晋升事务: 本地原子入库重编 + 云端 Git Patch 导出 & Canary Overlay)
             │
             ▼
            T7 (Sanbao 拉取遥测 + M7 坑点回流收件箱 + 引用安全退役门禁)
```

---

## Ticket 清单

| 编号 | Issue | 标题 | Blocked by | 端到端用户可见交付 |
|---|---|---|---|---|
| **T1** | `#24` | Alembic 迁移门禁与多源外部 Skill 收编分诊舱 | None | 补齐 Alembic 迁移链；用户在 `/lifecycle` 点击「导入外部 Skill」可通过上传 `.zip`/`SKILL.md`、粘贴文本或从 `Sanbao 待物化队列` 拉入候选，自动看到与存量 81 技能的同源重叠度并完成四选一立项分诊。 |
| **T2** | `#25` | 可执行安全主权扫描器（Spector）与六维结构医生门禁 | `#24` (T1) | 导入或新建版本后，1 秒内产出逐行定位的安全主权报告（提示注入、隐藏字符、高危命令、私有品牌词、`DSH`/`~/.dsh` 泄漏）与六维结构评分 + Sanbao 体积合规报告，`P0/P1` 自动标红锁死晋升。 |
| **T3** | `#26` | 在线精炼工坊、双栏 Diff、原子规则保真台账与 Sanbao 编译实时预览 | `#25` (T2) | 用户在 `/lifecycle/[id]` 内创建新修订、一键执行确定性规范化清洗、对比与外部原稿的逐行 Diff、逐条核销原稿定量规则（`MIGRATED`/`REWRITTEN`/`DROPPED`），并实时预览编译后的 Sanbao `60K SKILL.md` 与 `<=16` 文件清单。 |
| **T4** | `#27` | What-If 增量路由碰撞沙盒（`81+1` 全库零回归仿真） | `#25` (T2) | 用户为候选技能录入 `>=3` 正例与 `>=2` 近邻负例查询，一键仿真合入后的全库 BM25+CJK 路由表现，直观查看候选 `hit@1` 与存量 408+ 用例是否 `0 REGRESS`，定位冲突词与近邻技能。 |
| **T5** | `#28` | 预算硬熔断型 L1/L2/L3 分级评测工作台 | `#26` (T3) | 按三轴为候选技能定级并执行对应验收：L1 自动跑输入输出 Schema/断言测试，L2 以预注册 USD/Token 硬上限和拆分轻量判者执行任务对照，L3 完成结构化人工核销单，所有证据绑定当前修订哈希。 |
| **T6** | `#29` | 六门禁受控晋升发布事务、Git 补丁导出与云端 Canary Overlay | `#26`, `#27`, `#28` | 绑定 `AGT-XXX` 专家与业务场景后，校验六道门禁全绿（缺一返 `409`）；本地模式一键落盘 `skills/` 并重跑全套索引与市场编译；云端只读容器模式导出标准 Git Promotion Bundle 并支持开启带 TTL 的 `/api/market/v1/skills.json` Canary 灰度。 |
| **T7** | `#30` | Sanbao 市场拉取遥测、M7 坑点回流收件箱与引用安全退役闭环 | `#29` (T6) | 记录 Sanbao 端 `SKILL.md` 预检与 `bundle.zip` 下载聚合遥测；支持登记实战坑点并在复发 `>=2` 次时一键拉起新精炼修订；退役前自动扫描 `presets/workflows/graph` 下游依赖，零断链归档至 `archive/`。 |
