---
title: ADR-0003 Skill 全生命周期管理方案（八模块 + 五阶段实施）
doc_type: architecture
module: lifecycle
topic: skill-lifecycle-program
status: stable
created: 2026-12-08
updated: 2026-12-08
owner: self
source: human+ai
---

# ADR-0003: Skill 全生命周期管理方案

## Problem

生态内 skill 资产分散在至少六个异构位置，且没有统一的身份、质量门禁与组合层：

- **lute 本仓**：`skills/` 81 正式 + `under_review_skill/`/`archive/` 各 4；`xpert-skills/` 766 个证据包被误装成 skill（frontmatter 不达标、无生命周期）。
- **Sanbao `dsh-overseas-skills`**：~377 条目录元数据（skills/81-skills/fullstack/marketing/generic/extra 六份 manifest），**仓内无 skill 正文**——只有 ≤1400 字符 body_excerpt 证据快照；正文散落在 Career/skill-library（12,872 个 `NNNNN-name` 目录，同名多版本并存，如 `product-attribute-analyzer` 有 5 个候选）、`/Users/pray/技能库/`（genspark 217 目录 + Qoder 20,374 张轻量 .md 卡）、VOA/Accio_Skills（9）、Sage pilot-skills（23）、Sanbao backup（33）。
- **skill管理**（`Sage_hub/sage_skill_mangage/skill管理/`）：为非 git 的 34,468 位置库手工造了治理机制（loop-ledger-v5、writeback 回执 821 份、受控更新执行器、a4 密封任务集）——其中规范化/优化后的 canonical 版本已 writeback 回 `/Users/pray/技能库/`。
- **paper_to_skills**：`paper2skills-vault/` 1,708 张论文蒸馏知识卡 + playbook 渲染站（1,470 卡 + 39 playbook），与 Sanbao 共享 AGT/CO 组织分类法但是**方法/证据层资产**，不是可执行 skill。
- **xpert answers/**：766 tid 的 TASK+answer.json+attachments+deliverables+rubric，是现成的任务级考卷。

方法论参考（`skill反思.docx` + `skill管理/` 176 篇 spec + Sanbao iteration-runbook）给出的共识：lute 有状态机骨架但缺测量门禁；Sanbao 有 route_bench 迭代肌肉但无生命周期；skill管理有评测纪律但机制为非 git 环境过度建设；xpert/paper2skills 是证据与方法素材。**四者互补而非竞争。**

## Decision

确立八模块全生命周期架构，以 `assets/registry.yaml` 为唯一资产身份权威：

```
M0 资产盘点与身份 → M1 规范与结构 → M2 创建与立项 → M3 评测与质量门禁
     ↑                                                  │
M7 反馈与回流 ←── M6 业务场景方案 ←── M5 装配与路由 ←── M4 迭代与版本
```

关键决策（经逐题确认）：

1. **治理宿主 = lute_skills_starlink**。skill管理的账本/回执/执行器机制不移植——本仓有 git，版本/回滚/diff/blame 免费；只取其契约思想（判据三值、预算预注册、判者校准、数据驻留原则「算不出来的进仓」）。
2. **资产分四类登记**：`skill`（可路由可安装，进生命周期状态机）、`method-card`（paper2skills 1,708，仅注册为方法参考）、`evidence-pack`（xpert 类证据素材）、`workflow/playbook`（组合层）。registry 每资产一行：`id/kind/name/state/source/canonical_version/path/eval/pointers`。
3. **xpert 766 全量转正**：独立目录 `xpert-skills/xpert-<tid>/` + spec 全量改造（`name==dirname`、compatibility dict、README+manifest+触发词 description），走 `promotion_batch: xpert-wave-01` 批量晋升通道，不做 766 次个体孵化。
4. **Sanbao ~377 名全量物化**，但必须先过**三方对齐**：`scripts/align_sanbao_sources.py` 输出 `assets/sanbao-alignment.json`——Sanbao 目录名 × skill管理 writeback/rename 账本（canonical 版本指针）× 各候选根（Career 库/技能库/VOA/pilot/Sanbao backup）。`governed`（有 writeback 回执）> `resolved`（唯一候选）> `ambiguous`/`missing`（待人工）。物化取 canonical 版本正文，补 `.skill-meta/manifest.yaml` provenance。
5. **paper2skills 1,708 卡 = method-card**：进 registry 不进生命周期、不进目录页；与 xpert 证据包同属「证据/方法素材层」。
6. **评测两层并行**：L1 路由基准（移植 Sanbao route_bench 模式，description/whenToUse 改动必跑，自动门禁）；L2 任务级评测（xpert tid 的 rubric+golden+attachments 即考卷，三臂对照，批量授权+预算预注册）。
7. **组合层 = Sanbao preset 双机制**：`workflows.json`（分类→技能映射+persona）+ `preset-skills.json`（显式清单），53 专家各一份；分类≠任命红线保留。
8. **场景方案 = s2 工作流 playbook**：96 个 s2 先做 8 家族级验证，不追求全做；场景页=专家 preset × playbook 链 × tid 标杆案例。
9. **实施顺序**：P0 地基（registry+对齐+schema 补丁）→ P1 路由（route_bench 移植）→ P2 装配（presets+首批 playbook）→ P3 评测试点（首个 s2 家族三臂试点+迭代纪律文档化）→ P4 推广（766 改造重跑+Sanbao 物化+全量 registry）。

## Alternatives considered

- **直接把 skill管理整套机制搬进 lute**：否决——它的账本/回执/执行器是为无 git 的 34k 位置库造的轮子；lute 用 git 原生能力等价覆盖，避免双份事实源。
- **Career/skill-library 12,872 全量导入**：否决——同名多版本、质量参差；registry 只登记为 collection（指向其自有 inventory 索引），按需经对齐解析取用。
- **xpert 766 走个体孵化**：否决——766 次六问/评审不可行；批量晋升+统一 spec 改造+后续按需迭代。
- **paper2skills 卡当 skill 管理**：否决——`doc_type: knowledge` 方法卡与可执行 skill 不同范畴，强行进生命周期会污染路由与评测。
- **先做任务级评测再做路由基准**：否决——路由基准便宜且是所有后续改动的前置门禁；任务评测贵，按批推进。

## Consequences

- `assets/` 目录职能扩展：除架构图外新增 `registry.yaml`（生成物）与 `sanbao-alignment.json`（对齐证据）。
- 新增两条数据管道：`scripts/build_asset_registry.py`、`scripts/align_sanbao_sources.py`；外部源全部只读，快照入仓。
- Sanbao 物化是多阶段工程：P0 只产出对齐清单，`ambiguous`/`missing` 项需人工裁决后才进 `skills/`。
- `universal-skill-schema.md` 需补 `method-card`/`evidence-pack` 制品类定义；validator 对两类制品降级为 warn 级。
- xpert 改造涉及目录改名（`<tid>`→`xpert-<tid>`）与 121MB 重传服务器，安排在 P4。
- registry 引用外部绝对路径仅作溯源指针，不进生产镜像；生产只消费 `src/backend/app/data/` 快照。
- 后续每个模块的 tickets 见 `docs/plans/skill-lifecycle-program.md`。
