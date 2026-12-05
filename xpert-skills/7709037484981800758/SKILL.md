---
name: xpert-7709037484981800758
description: "零售损耗与防损工作流是「供应链与仓储」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖损耗监控、根因分析、防损措施制定与效果追踪的全链路管理。 触发：制定零售防损措施、零售损耗与防损工作流、仓储主管"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037484981800758"
  s2: "零售损耗与防损工作流"
  s3: "制定零售防损措施"
  experts: ["AGT-017", "AGT-018"]
  source: xpert-answer-pack
---
# 制定零售防损措施

> 二级工作流「零售损耗与防损工作流」· 三级任务「制定零售防损措施」· tid `7709037484981800758` · 隶属专家 AGT-017, AGT-018 · 状态 ready

## 技能说明

零售损耗与防损工作流是「供应链与仓储」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖损耗监控、根因分析、防损措施制定与效果追踪的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **损耗率核算完整且口径正确** — 12个核算单元（2仓×6品类）须逐单元复算出库金额、三路损耗金额与损耗率；出库合计36,500,000.00元、损耗合计212,900.00元、综合损耗率0.583288%；分母统一为不含税出库金额
2. **三路损耗归集与占比正确** — 破损39,800.00元（18.6920%）、丢失38,100.00元（17.8956%）、盘亏135,000.00元（63.4099%）；三路合计=损耗合计，差异=0
3. **防损规则阈值判定完整正确** — R1~R6全部判定；R2触发（U01奶粉辅食0.696154%>0.60%、U05母婴玩具1.516667%>0.80%）、R3超阈8起全部立案、R4盘亏占比63.4099%>60%触发、R5运输占比50.1926%>50%触发、R1无红线…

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

- 本地安装：`cp -r xpert-skills/7709037484981800758 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037484981800758/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
