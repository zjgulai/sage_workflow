---
name: xpert-7709037502481518390
description: "库存分配与调拨工作流是「需求计划、库存与补货」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖调拨需求测算、约束执行、成本分级与审批单编制的全链路质量门禁。 触发：提交库存调拨审批、库存分配与调拨工作流、库存调拨专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037502481518390"
  s2: "库存分配与调拨工作流"
  s3: "提交库存调拨审批"
  experts: ["AGT-017", "AGT-020"]
  source: xpert-answer-pack
---
# 提交库存调拨审批

> 二级工作流「库存分配与调拨工作流」· 三级任务「提交库存调拨审批」· tid `7709037502481518390` · 隶属专家 AGT-017, AGT-020 · 状态 ready

## 技能说明

库存分配与调拨工作流是「需求计划、库存与补货」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖调拨需求测算、约束执行、成本分级与审批单编制的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **调拨缺口测算完整且口径正确** — 12条需求均按MAX(目标库存-当前可用-在途量,0)计算；缺口合计4730件，整箱申报量4682件，尾数缺口48件
2. **箱规取整执行准确** — 整箱申报量按INT(缺口/箱规)×箱规计算；批准调拨4166件且逐行数量为SKU箱规倍数
3. **调出可调量与批次分配逻辑正确** — 20条候选批次按优先级分配；本次分配量=MIN(批次整箱可调,分配前剩余量)；分配合计4166件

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

- 本地安装：`cp -r xpert-skills/7709037502481518390 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037502481518390/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
