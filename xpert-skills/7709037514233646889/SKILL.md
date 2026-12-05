---
name: xpert-7709037514233646889
description: "店铺经营计划工作流是「店铺运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖销售目标拆解、货品结构规划、活动日历制定与目标差异复盘的全周期经营计划管理。 触发：规划店铺货品结构、店铺经营计划工作流、商品企划经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037514233646889"
  s2: "店铺经营计划工作流"
  s3: "规划店铺货品结构"
  experts: ["AGT-021", "AGT-001"]
  source: xpert-answer-pack
---
# 规划店铺货品结构

> 二级工作流「店铺经营计划工作流」· 三级任务「规划店铺货品结构」· tid `7709037514233646889` · 隶属专家 AGT-021, AGT-001 · 状态 ready

## 技能说明

店铺经营计划工作流是「店铺运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖销售目标拆解、货品结构规划、活动日历制定与目标差异复盘的全周期经营计划管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **SKU角色矩阵判定正确** — 按R-01优先级清仓>形象>引流>利润判定24个在售SKU：清仓3、形象4、引流9、利润8；关键归属包括TR-ST01为利润款、FM-IM04为形象款、DP-NP04/PC-SU04/TR-CR03为新品形象款
2. **贡献度勾稽完整** — 以近8周24个在售SKU为分母输出GMV与毛利贡献：GMV总额CNY 5,074,544、毛利总额CNY 2,132,176；引流/利润/形象/清仓GMV为2,392,760/1,548,040/857,184/276,560，毛利为955…
3. **类目目标宽度与角色缺口正确** — 按R-02：目标宽度=ceil(类目GMV目标÷单品GMV基准)，纸尿裤6/奶粉5/辅食5/洗护5/玩具5/出行装备4，合计30；在售24，净缺口6；逐类目角色缺口为纸尿裤利润+1、奶粉利润+1、辅食形象+1、洗护利润+1、玩具形象+1、出…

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

- 本地安装：`cp -r xpert-skills/7709037514233646889 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037514233646889/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
