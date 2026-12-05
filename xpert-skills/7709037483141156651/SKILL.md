---
name: xpert-7709037483141156651
description: " 触发：检验转化实验结果、转化率优化工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037483141156651"
  s2: "转化率优化工作流"
  s3: "检验转化实验结果"
  experts: ["AGT-023", "AGT-035"]
  source: xpert-answer-pack
---
# 检验转化实验结果

> 二级工作流「转化率优化工作流」· 三级任务「检验转化实验结果」· tid `7709037483141156651` · 隶属专家 AGT-023, AGT-035 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **SRM样本比例失配校验正确** — 对A/B组UV占比做卡方拟合检验（期望50/50，df=1）：合计96,459，A组48,352（50.13%）/B组48,107（49.87%），χ²=0.622，p=0.43≥0.01，判分流有效；并结合附件05埋点校验（曝光99.7%…
2. **主效应z检验复算正确** — 两比例z检验（pooled）逐项复算：p_A=8,945/48,352=18.50%、p_B=9,724/48,107=20.21%、p_pool=18,669/96,459=19.35%、SE(pooled)=0.00254、z=6.74…
3. **置信区间与MDE对照正确** — 率差95%CI=(p_B−p_A)±1.96×SE_unpooled=[+1.21pp,+2.21pp]；相对提升95%CI=率差CI/p_A=[+6.57%,+11.96%]；明确指出点估计+9.26%≥MDE但CI下限6.57%<8%，…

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

- 本地安装：`cp -r xpert-skills/7709037483141156651 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037483141156651/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
