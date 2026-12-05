---
name: xpert-7709037543706545939
description: "即时配送调度监控工作流是「供应链与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖即时配送订单量预测、运力需求测算、履约异常识别分级、升级处置与服务水平监控的全流程质量门禁。 触发：预测区域即时订单量、即时配送调度监控工作流、履约调度专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037543706545939"
  s2: "即时配送调度监控工作流"
  s3: "预测区域即时订单量"
  experts: ["AGT-020", "AGT-019"]
  source: xpert-answer-pack
---
# 预测区域即时订单量

> 二级工作流「即时配送调度监控工作流」· 三级任务「预测区域即时订单量」· tid `7709037543706545939` · 隶属专家 AGT-020, AGT-019 · 状态 ready

## 技能说明

即时配送调度监控工作流是「供应链与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖即时配送订单量预测、运力需求测算、履约异常识别分级、升级处置与服务水平监控的全流程质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **基线清洗与同星期几基准统计** — 剔除异常日38行（极端天气/系统故障/双11全区）后按分区×星期几复算剔除后均值、样本标准差（n-1）与纳入天数，纳入天数≥4
2. **大促系数合成与门店调整** — 综合系数U=期别基础系数×平台大促系数×满减系数，门店调整F=1+参与率×(U-1)，期件单价系数用于件量折算，直播时段订单×1.15
3. **小时级订单/件量预测** — 16分区×8天×15小时档=1920行；订单量=同星期几基准×小时份额×F×直播系数，件量=订单量×单均件数×期件单价系数，小时份额按分区合计=1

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

- 本地安装：`cp -r xpert-skills/7709037543706545939 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037543706545939/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
