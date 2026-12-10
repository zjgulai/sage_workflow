---
title: 组织×场景×专家×任务×技能 五级分类目录
doc_type: spec
module: catalog
topic: org-taxonomy
status: draft
created: 2026-12-06
updated: 2026-12-11
owner: self
source: human+ai
---

# 组织×场景×专家×任务×技能 五级分类目录

> **规模注记（2026-12-11）**：本文书写于 81 skills 时代，文中「81」为设计期计数；当前正式池已扩至 249 skills（53/53 专家零空窗），五级模型与映射机制不变。

## 1. 问题

`layout/skills_structure.csv` 的 `business_domain` 字段只有 7 个取值，81 个 skill 中 64 个（79%）归入「跨境电商」，且取值混用业务轴（跨境电商/数据分析）与技术轴（知识工程/Skill管理/开发工具/文档处理）。筛选失效、面向对象不清。

## 2. 目标模型

五级递进目录，**级联筛选而非严格树**（层级间是多对多关系）：

```
L1 组织 ──────── Sanbao organization-graph.json（4 平面）+ MGT 管理层 3 岗
L2 业务场景 ───── Sanbao skill-taxonomy-v2（8 大场景 → 28 细分场景）
L3 专家 ──────── Sanbao 53 岗（50 AGT + 3 MGT，role-catalog.json）
L4 任务场景 ───── xpert wave_plan.json（零售电商 → s2×96 → s3×455）
L5 技能 ──────── 叶子两类：lute skills/ 81 个 + xpert 766 个 tid 答案包
```

### 各级数据源（全部为快照，落 `src/backend/app/data/`）

| 级 | 数据源 | 说明 |
|---|---|---|
| L1 组织 | `AI-Native-Organization/docs/04-organization/organization-graph.json` | PLN-MGT/PLN-OPS/独立控制/数据与Agent平台 4 平面，plane→role_ids |
| L1+ | `management-catalog.json` | MGT-001~003（天時CEO/地利CGO/人和CGOv） |
| L2 场景 | `dsh-overseas-skills/docs/skill-taxonomy-v2.md` + `manifest/role-assignments.json` | 8 大场景 a~h + 细分场景；role-assignments 给每个技能标 scenario/sub |
| L3 专家 | `docs/05-agents/role-catalog.json` + Sanbao `manifest/role-records.json` | 50 AGT：alias/title/mission/skills[3]/artifact/boundary/group/scenarios/flows；group 为 8 个域视图 |
| L4 任务场景 | `xpert/batches/wave_plan.json` | 766 tid 的 s2/s3 层级（现有 `xpert_scenarios.json` 已含此树） |
| L5 技能·lute | `layout/skills_structure.csv` + SKILL.md frontmatter | 81 个正式 skill，带前缀命名（cbec-*/mkt-*/da-*…） |
| L5 技能·xpert | `xpert/answers/<tid>/answer.json` | 766 tid 全字段齐备：二级skill/三级skill/skill描述/对应岗位/提示词 |

### 关键事实

- Sanbao `role-assignments.json` 已把 293 个技能（出海223+AI全栈70）归位到岗位，含 `roles[]`/`scenario`/`sub`/`confidence`/`evidence`；覆盖 225/293，无岗 68 个如实登记。
- xpert 每 tid 的 `对应岗位` 是自由文本岗位串（331 种组合），**不是** AGT id，需映射。
- lute 81 个 skill 名带前缀，Sanbao 用无前缀 canonical 名；`81-mapping.json` aliases 仅覆盖 18 个。

## 3. 映射线（归位工程）

| 编号 | 线 | 内容 | 方法 |
|---|---|---|---|
| M1 | 名桥接 | lute 前缀名 → Sanbao canonical 名 | 81-mapping aliases + 后缀匹配 + 描述相似度 + 人工复核 |
| M2 | xpert 岗位归位 | 766 tid → 53 岗 | **已落地**：96 个 s2 工作流名 → 专家人工归位表（`scripts/build_expert_mappings.py` 的 `S2_EXPERT_MAP`），tid 经 s2 继承；`对应岗位` 原文保留为展示字段 |
| M3 | lute 专家归位 | 81 skill → 53 岗 | **已落地**：M1 桥接继承 role-assignments + 剩余 71 个按名前缀/语义人工归位（`LUTE_SKILL_MAP`），覆盖 81/81 |

## 4. 交付形态（两步走）

**第一步（本期）**：数据管道 + 只读级联浏览页
- `scripts/build_org_taxonomy.py`：三仓数据合并 → `src/backend/app/data/org_taxonomy.json`
- `GET /api/taxonomy`（公开白名单，与 `/api/scenarios` 同级）
- catalog 页新增「组织视图」：L1 平面卡 → L2 场景 → L3 专家级联；专家下展示其技能与任务场景
- xpert tid 归位先挂 `对应岗位` 原文分组（不做 AGT 映射也能跑通）

**第二步（已完成）**：M2/M3 归位落地——`scripts/taxonomy_mappings.json`（tid_experts 766 条全覆盖 + lute_skill_experts 71 条），`build_org_taxonomy.py` 合并进 `experts[]`；专家卡新增「任务场景」（s2 工作流 × tid 数）与「仓内技能」两个区块。未被 xpert 工作流覆盖的 8 个专家（MGT-002/003、AGT-002/010/011/012/013/048）如实显示为空，不补映射。

**第三步（已完成）**：tid → 标准 Agent Skill 包。`scripts/build_xpert_skill_packages.py` 把 xpert `answers/<tid>/` 重组成 `xpert-skills/<tid>/`（SKILL.md + references/{task,rubric,golden,meta,doubao} + examples/prompt.txt + assets/{inputs,deliverables}，排除 tmp/simulation/doubao_output 过程产物），766 包全量约 100MB，`xpert-skills/index.json` 为发现清单。后端 `GET /api/xpert-skills`（?q= 检索）、`GET /api/xpert-skills/{tid}`（详情）、`GET /api/xpert-skills/{tid}/bundle.zip`（整包下载）；catalog 页 s3 节点下挂 tid 芯片，点击开抽屉（概览/提示词/评分标准/参考答案/任务档案/资产与安装六 tab）。安装方式：目录即标准 skill 包，`cp -r` 到 `~/.agents/skills/` 等任意 skills 目录。

## 5. 红线

- Sanbao/xpert 均为 private 仓，**不运行时拉取**；数据一律快照入仓，更新走「重跑脚本 + commit」。
- `business_domain` 字段保留（职能轴语义），新增 `scenario` 字段走 `sync_skills.py` 路径，不手改生成物。
- 无归位证据的条目进「未归位」桶，不编造映射（沿用 Sanbao gap 纪律）。
- 前端沿用 `<details>` 折叠树与卡片网格现有模式，不引入新状态管理。

## 6. 验收

- `/api/taxonomy` 返回五级完整树，计数可溯：4+3 组织、8 场景、53 专家、96+455 任务场景、81+766 技能
- 页面级联筛选可用；每个专家可下钻到技能与 tid
- `tsc --noEmit` 通过；治理门禁不受影响（不动 layout/ 生成物）
