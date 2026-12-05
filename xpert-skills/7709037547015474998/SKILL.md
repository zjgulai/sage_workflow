---
name: xpert-7709037547015474998
description: "店铺经营计划工作流是「店铺运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖销售目标拆解、货品结构规划、活动日历制定与目标差异复盘的全周期经营计划管理。 触发：规划店铺货品结构、店铺经营计划工作流、商品企划经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037547015474998"
  s2: "店铺经营计划工作流"
  s3: "规划店铺货品结构"
  experts: ["AGT-021", "AGT-001"]
  source: xpert-answer-pack
---
# 规划店铺货品结构

> 二级工作流「店铺经营计划工作流」· 三级任务「规划店铺货品结构」· tid `7709037547015474998` · 隶属专家 AGT-021, AGT-001 · 状态 ready

## 技能说明

店铺经营计划工作流是「店铺运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖销售目标拆解、货品结构规划、活动日历制定与目标差异复盘的全周期经营计划管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **生命周期机制边界正确** — 明确本题主线是新品引入+末位汰换的生命周期进出机制；不重做品类角色矩阵或宽度深度规划；声明基准日2026-03-27、近90天=2025-12-27~2026-03-26、常规SKU容量不含4个既存清仓SKU
2. **角色贡献勾稽正确** — 按销量×售价逐SKU勾稽：正常在售36个SKU GMV 2,366,600元，既存清仓4个SKU GMV 33,360元，总计2,399,960元；引流12个/712,805元/29.7%、利润16个/1,148,680元/47.9%、形象…
3. **新品硬门槛与综合评分正确** — 硬门槛为合规≥85、供应≥75、毛利率≥类目底线；综合分=市场需求30%+复购潜力20%+角色契合20%+毛利竞争力15%+供应稳定15%；NP-F02合规82硬拒绝、NP-S03供应73硬拒绝、NP-T03综合72.5低分拒绝

## 文件地图

| 路径 | 内容 |
|---|---|
| `examples/prompt.txt` | 提示词全文 + 附件清单 |
| `references/task.md` | 任务档案（场景摘要/关键数字） |
| `references/rubric.md` | 评分标准（判分点 × 7 维） |
| `references/golden.md` | 理想执行步骤 + 黄金回复 |
| `references/meta.json` | 结构化元数据 |
| `references/doubao.md` | 豆包实测评级与输出节选 |
| `assets/inputs/` | 输入附件原文件 |
| `assets/deliverables/` | 黄金交付物样例 |

## 安装与复用

本目录是标准 Agent Skill 包（SKILL.md + references/ + assets/）。

- 本地安装：`cp -r xpert-skills/7709037547015474998 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037547015474998/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
