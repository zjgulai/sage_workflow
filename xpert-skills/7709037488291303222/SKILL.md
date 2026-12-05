---
name: xpert-7709037488291303222
description: "即时配送调度监控工作流是「履约与配送」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从\"大促订单高峰或时段运力预警触发\"启动，编排原子Skill并交付\"形成可审计的区域订单量预测与运力测算结果\"。 触发：预测区域即时订单量、即时配送调度监控工作流、调度运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488291303222"
  s2: "即时配送调度监控工作流"
  s3: "预测区域即时订单量"
  experts: ["AGT-020", "AGT-019"]
  source: xpert-answer-pack
---
# 预测区域即时订单量

> 二级工作流「即时配送调度监控工作流」· 三级任务「预测区域即时订单量」· tid `7709037488291303222` · 隶属专家 AGT-020, AGT-019 · 状态 ready

## 技能说明

即时配送调度监控工作流是「履约与配送」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从"大促订单高峰或时段运力预警触发"启动，编排原子Skill并交付"形成可审计的区域订单量预测与运力测算结果"。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **预测窗口与同星期几基准口径建立完整正确** — 预测窗口=2026-12-04至2026-12-10共7天、覆盖一个周末；同星期几基准=该分区同星期几近8周日订单量均值；预测日订单量=基准×活动系数×天气系数；分区日预测84行=12分区×7天
2. **分区日订单量预测核算正确** — 84行分区日预测全部正确：每行预测日订单量=同星期几8周均值×当日活动系数×天气系数；全网合计39,768.41单、97,308.57件
3. **小时级订单量拆分正确且勾稽闭合** — 84行×16小时档=1,344格小时订单量全部正确：小时订单量=预测日订单量×同星期几小时占比；每行16档合计=预测日订单量、日合计勾稽差=0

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

- 本地安装：`cp -r xpert-skills/7709037488291303222 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488291303222/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
