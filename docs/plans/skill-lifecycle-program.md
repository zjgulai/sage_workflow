---
title: Skill 全生命周期管理方案 — 分阶段执行 Tickets
doc_type: plan
module: lifecycle
topic: skill-lifecycle-program
status: active
created: 2026-12-08
updated: 2026-12-08
owner: self
source: ADR-0003
---

# Skill 全生命周期管理 — 分阶段 Tickets

> 上游决策：`docs/adr/ADR-0003-skill-lifecycle-full-program.md`（八模块 M0–M7）。
> 本文件只列可执行切片；每张票完成后在状态列标注 commit/证据。

## P0 地基（registry + 对齐 + schema 补丁）

| # | Ticket | 产出 | 验收 |
|---|--------|------|------|
| P0-1 | `scripts/build_asset_registry.py` | `assets/registry.yaml` | 覆盖 lute 四目录 + xpert 766 + Sanbao ~377 + method-card 1,708 + collections 登记；重跑幂等 |
| P0-2 | `scripts/align_sanbao_sources.py` | `assets/sanbao-alignment.json` | ~377 名全部有 status；governed/resolved/ambiguous/missing 统计输出 |
| P0-3 | schema 补丁 | `docs/universal-skill-schema.md` 新增 method-card/evidence-pack 制品类 | 两类结构定义+validator 适用级别说明 |
| P0-4 | 本 ADR + tickets 落盘 | 本文件 + ADR-0003 | commit |

## P1 路由门禁（route_bench 移植）

| # | Ticket | 产出 | 验收 |
|---|--------|------|------|
| P1-1 | `eval/routing-bench.json` 基准集 v0 | 81 正式 skill 的 query→skill 期望映射（每 skill ≥3 正例+2 负例，LLM 辅助生成+人工抽检） | 覆盖 81/81 |
| P1-2 | `scripts/route_bench.py` | 词法秒筛+LLM 抽检两档，输出 hit/miss/top-k | 对当前 81 skill 跑通出基线分 |
| P1-3 | 门禁接入 | description/whenToUse 变更时强制跑 bench；`eval/runs/` 自动 diff REGRESS/FIXED | 故意改坏一条 description 能被拦下 |
| P1-4 | lifecycle 页读数 | 最近路由分接入闭环台账 | 页面可见 |

## P2 装配层（presets + 首批 playbook）

| # | Ticket | 产出 | 验收 |
|---|--------|------|------|
| P2-1 | `presets/` 目录 + workflows.json/preset-skills.json 格式 | Sanbao 格式移植，53 专家各一份（技能清单带版本 pin） | 53/53 preset 生成，schema 校验过 |
| P2-2 | assembly 投影 | org_taxonomy 增加 expert→preset→skills 链路字段 | `/api/taxonomy` 可查 |
| P2-3 | 首批 8 家族 playbook | 按 skill管理 8 责任域选 s2 工作流各一份 Playbook v1（触发/成员+版本/IO 契约/交接/质量门/角色） | 8 份文档过评审 |
| P2-4 | 场景方案视图 | catalog 页：场景→专家 preset→playbook→tid 标杆 | 可点通 |

## P3 评测试点 + 迭代纪律

| # | Ticket | 产出 | 验收 |
|---|--------|------|------|
| P3-1 | 任务级评测管线 v0 | 选 1 个 s2 家族的 tid 子集（~20 题）：rubric+golden+attachments 组卷，三臂（无skill/旧版/新版）跑分 | 读数落盘 `eval/reports/`，预算预注册记录 |
| P3-2 | 判者校准 | 双判者分+分歧仲裁流程（采 skill管理 Q5 做法） | 校准记录入仓 |
| P3-3 | 迭代纪律文档化 | 五层失败抽象流程+原子规则迁移保真+改名扫指针红线写进 `docs/workflows/` | 成文 |
| P3-4 | 失败归因 checklist | docx 附录 B 顺序表工具化 | 可用 |

## P4 推广（批量物化 + 全量接入）

| # | Ticket | 产出 | 验收 |
|---|--------|------|------|
| P4-1 | xpert spec 改造 | `build_xpert_skill_packages.py` 修模板（compatibility dict/name==dirname/README/manifest/触发词）→ 766 包重跑 | 抽查 3 包过 validator warn 级 |
| P4-2 | xpert 晋升 | 766 tid 批量进 `skills/` 命名空间或保持独立目录+registry promotion_batch 标记（按 ADR-0003 §3 定稿） | registry 状态=production |
| P4-3 | Sanbao 物化 | alignment.json 中 governed+resolved 项物化进 `skills/`（~目标 300+），ambiguous 人工裁决 | 物化包过 validator+provenance 完整 |
| P4-4 | registry 全量刷新 | build_asset_registry 重跑，registry 覆盖全部资产 | counts 与普查一致 |
| P4-5 | 部署 | rsync+compose 重建（xpert 改名=121MB 重传一次） | 生产验收清单过 |

## 待人工裁决队列（P0-2 产出后）

- `ambiguous`：同名多版本无 governed 指针 → 逐条选 canonical 或判重名变体
- `missing`：Sanbao 名在所有候选根都找不到 → 确认是否退役/改名
