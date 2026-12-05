---
name: xpert-7709037467600654116
description: "库存健康与清理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖库存健康度评估、临期/滞销风险识别、清理方案制定与进度监控的全链路质量门禁。 触发：监控库存清理进度、库存健康与清理工作流、库存计划专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467600654116"
  s2: "库存健康与清理工作流"
  s3: "监控库存清理进度"
  experts: ["AGT-017"]
  source: xpert-answer-pack
---
# 监控库存清理进度

> 二级工作流「库存健康与清理工作流」· 三级任务「监控库存清理进度」· tid `7709037467600654116` · 隶属专家 AGT-017 · 状态 ready

## 技能说明

库存健康与清理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖库存健康度评估、临期/滞销风险识别、清理方案制定与进度监控的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **数据口径与输入解析** — 正确读取5份附件并统一口径：处置量=销量+调拨出库+报损出库，回流量=退货回仓+调拨入库，剩余库存=期初-处置+回流
2. **周度进度状态判定** — 272条周度记录全部判定：周偏差率=(处置量-周计划)/周计划，>+15%超前、[-15%,+15%]按计划、[-50%,-15%)滞后、<-50%停滞
3. **批次状态与计划完成率** — 68个批次逐一计算计划完成率=累计处置量/计划清理量，并按100%/80%/50%分为已完成/推进中/滞后风险/停滞危急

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

- 本地安装：`cp -r xpert-skills/7709037467600654116 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467600654116/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
