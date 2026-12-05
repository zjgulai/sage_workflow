---
name: xpert-7709037511327174454
description: "订单履约监控工作流是「订单与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖订单承诺时效计算、履约节点监控、异常状态更新与延误识别的全链路时效管理。 触发：识别订单履约延误、订单履约监控工作流、履约分析专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037511327174454"
  s2: "订单履约监控工作流"
  s3: "识别订单履约延误"
  experts: ["AGT-020"]
  source: xpert-answer-pack
---
# 识别订单履约延误

> 二级工作流「订单履约监控工作流」· 三级任务「识别订单履约延误」· tid `7709037511327174454` · 隶属专家 AGT-020 · 状态 ready

## 技能说明

订单履约监控工作流是「订单与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖订单承诺时效计算、履约节点监控、异常状态更新与延误识别的全链路时效管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **期间边界与判定口径建立正确** — 四期间边界正确（常态期A 2026-04-01~05-31、618峰值期 2026-06-01~06-30、常态期B 2026-09-01~10-31、双11峰值期 2026-11-01~11-30）；延误判定=实际签收日-承诺送达日>0，…
2. **延误订单识别与延误天数计算正确** — 200条签收订单逐单识别正确：延误62单、提前签收27单、正常111单；延误天数合计205天、平均3.306452天；单均延误天数容差±0.000001
3. **原因家族归因正确** — 已归因延误60单全部正确归入五家族：干线拥堵24、末端派送15、分拨积压11、清关6、仓配4；O3节点按线路类型分化（跨境=清关、国内=分拨积压）；归因缺口2单（节点轨迹缺失）正确列示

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

- 本地安装：`cp -r xpert-skills/7709037511327174454 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037511327174454/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
