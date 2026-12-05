---
name: xpert-7709037520257126180
description: "组织与零售人力规划工作流是「人力资源」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖组织编制、能力评估、需求预测、人力供给与成本测算的全周期管理。 触发：预测零售人力需求、组织与零售人力规划工作流、人力资源经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037520257126180"
  s2: "组织与零售人力规划工作流"
  s3: "预测零售人力需求"
  experts: ["AGT-004"]
  source: xpert-answer-pack
---
# 预测零售人力需求

> 二级工作流「组织与零售人力规划工作流」· 三级任务「预测零售人力需求」· tid `7709037520257126180` · 隶属专家 AGT-004 · 状态 ready

## 技能说明

组织与零售人力规划工作流是「人力资源」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖组织编制、能力评估、需求预测、人力供给与成本测算的全周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **订单与GMV基础数据聚合准确** — 正确聚合附件02存量6渠道与附件03东南亚SG+MY共72行月度流水：H2总订单309,600单（存量260,700+SEA 48,900，其中SG 26,150/MY 22,750），总GMV $19,772,650.00（¥140,38…
2. **R-02订单→FTE测算公式执行正确** — 严格应用四职能各自人效与四维拆分口径计算：WMS(/2200, SEA×1.15)、运营(固定6.00+SEA刚性1.00/2.00+订单/3500)、客服(存量12%/SEA 16%×1.25再/480)、直播(存量+SEA×1.10再/…
3. **R-03永久编制核定与峰值弹性区分正确** — 按10月（SEA达产常态基准月）Base_FTE向上取整核定H2永久编制上限68人（WMS 21/运营21/客服13/直播13），明确区分常态需求362.30 vs 大促峰值89.15人月及编制内需求379.36 vs 纯峰值弹性72.09…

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

- 本地安装：`cp -r xpert-skills/7709037520257126180 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037520257126180/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
