---
name: xpert-7709037456608481087
description: "客户投诉处理工作流是「客户体验与售后服务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖投诉受理、事实核验、方案制定、赔付审批与根因改进的全链路质量门禁。 触发：制定投诉解决方案、客户投诉处理工作流、客服专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037456608481087"
  s2: "客户投诉处理工作流"
  s3: "制定投诉解决方案"
  experts: ["AGT-037"]
  source: xpert-answer-pack
---
# 制定投诉解决方案

> 二级工作流「客户投诉处理工作流」· 三级任务「制定投诉解决方案」· tid `7709037456608481087` · 隶属专家 AGT-037 · 状态 ready

## 技能说明

客户投诉处理工作流是「客户体验与售后服务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖投诉受理、事实核验、方案制定、赔付审批与根因改进的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **方案矩阵判定完整** — 30张工单全部按R-03矩阵定方案：核实结论为待核实→先核实后处理（3张，0成本）、不属实→证据说明拒绝（3张，P0升级人工挽留仍0成本）、属实/部分属实24张按类型×严重度×诉求执行——物流延误/未收到货须物流状态含超时/退回/清关/查验…
2. **多币种折算正确** — 6币种按附件04汇率折算USD：USD÷1、THB÷33.50、MYR÷4.20、SGD÷1.32、PHP÷58.00、JPY÷150.00；订单金额USD=原币÷汇率四舍五入至分，争议金额USD同法；示例CP-2001 2190THB=$…
3. **方案金额计算正确** — 退款=订单USD或争议USD×比例（四舍五入至分）；补偿=属实/部分属实且经济成本>0时按费率（属实P0=5%/P1=2%/P2=1%、部分P0=3%/P1=1.5%/P2=0.5%）×订单USD、上限P0=$20/P1=$10/P2=$5…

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

- 本地安装：`cp -r xpert-skills/7709037456608481087 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037456608481087/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
