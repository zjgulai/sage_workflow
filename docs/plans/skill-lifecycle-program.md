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

| # | Ticket | 产出 | 验收 | 状态 |
|---|--------|------|------|------|
| P0-1 | `scripts/build_asset_registry.py` | `assets/registry.yaml` | 覆盖 lute 四目录 + xpert 766 (`evidence-pack`) + Sanbao 377 + method-card 1,480 | done |
| P0-2 | `scripts/align_sanbao_sources.py` | `assets/sanbao-alignment.json` | 377 名全覆盖；Lute-81 全前缀+正文指纹消歧后 `286/377` 已确认（`already-in-lute=75`） | done |
| P0-3 | schema 补丁 + validator 实装 | `docs/universal-skill-schema.md` + `validate-skill.py --artifact-kind` | 支持 `skill`/`evidence-pack`/`method-card` 自动识别与分级校验 + Sanbao 分发硬边界 | done |
| P0-4 | 本 ADR + tickets 落盘 | 本文件 + ADR-0003 | commit | done |

## P1 路由门禁（route_bench 移植）

| # | Ticket | 产出 | 验收 | 状态 |
|---|--------|------|------|------|
| P1-1 | `eval/routing-bench.json` 基准集 v0 | 81 正式 skill 的 408 条正负向映射 | 覆盖 81/81 | done |
| P1-2 | `scripts/route_bench.py` + `skills/_shared/bm25_search.py` | 共享 BM25+CJK 2/3-gram+负向排斥算子（前后端统一复用） | `hit@1=94.8%`, `hit@3=98.5%`, `mrr=0.968` | done |
| P1-3 | 门禁接入 | `scripts/gate.py` 与 `.github/workflows/ci.yml` 强制 `--gate --threshold 0.94` | 回归自动阻断 | done |
| P1-4 | lifecycle / diagnostic 页读数 | `/api/lifecycle/routing` + `/api/home/diagnostics`（匿名公开可读） | 页面实时可见 | done |

## P2 装配层（presets + 首批 playbook + Sanbao 市场流）

| # | Ticket | 产出 | 验收 | 状态 |
|---|--------|------|------|------|
| P2-1 | `presets/` 目录 + `/api/market/v1/presets.json` | 53 专家预设（155 个已安装 skill pin）+ 8 家族全非空装配 | 53/53 生成 | done |
| P2-2 | assembly 投影 | `org_taxonomy.json` 75/81 技能桥接 + `/api/taxonomy` | API 公开可查 | done |
| P2-3 | 首批 8 家族 playbook | `presets/playbooks/a-market..h-enable.md` | 8/8 家族均有已装技能 | done |
| P2-4 | 场景方案视图 + Sanbao 市场中心 | `/catalog/scenarios` + `/market`（一键接源 + 60K SKILL.md 预检 + `<=16` 文件合规包） | 全链路可点通 | done |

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
