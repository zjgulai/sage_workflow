---
name: xpert-7709037526643740435
description: "供应商绩效与退出工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖供应商绩效指标核算、风险识别、考核评级、整改与退出决策的全周期管理。 触发：计算供应商质量指标、供应商绩效与退出工作流、质量工程师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037526643740435"
  s2: "供应商绩效与退出工作流"
  s3: "计算供应商质量指标"
  experts: ["AGT-014", "AGT-018"]
  source: xpert-answer-pack
---
# 计算供应商质量指标

> 二级工作流「供应商绩效与退出工作流」· 三级任务「计算供应商质量指标」· tid `7709037526643740435` · 隶属专家 AGT-014, AGT-018 · 状态 ready

## 技能说明

供应商绩效与退出工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖供应商绩效指标核算、风险识别、考核评级、整改与退出决策的全周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **批次判定规则与三态分流** — 96批逐批判定合格/返工/拒收，合格84、返工6、拒收6，合计=96
2. **批次判定明细公式完整性** — 96行含缺陷率、批次判定、到货金额、CAPA编号、处置核对、复核核对等计算列且为真实公式
3. **质量指标计算正确性** — 批次合格率=87.500000%、整体缺陷率=0.376118%、缺陷PPM=3,761.18、拒收率=6.250000%、到货金额合计=¥12,368,277.75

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

- 本地安装：`cp -r xpert-skills/7709037526643740435 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037526643740435/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
