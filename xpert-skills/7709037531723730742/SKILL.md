---
name: xpert-7709037531723730742
description: " 触发：核验渠道合同条款、渠道战略与拓展工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037531723730742"
  s2: "渠道战略与拓展工作流"
  s3: "核验渠道合同条款"
  experts: ["AGT-024", "AGT-025"]
  source: xpert-answer-pack
---
# 核验渠道合同条款

> 二级工作流「渠道战略与拓展工作流」· 三级任务「核验渠道合同条款」· tid `7709037531723730742` · 隶属专家 AGT-024, AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **批次范围与合同索引完整性** — 正确识别2026-Q1批次共36份渠道合同，逐份使用合同编号、渠道、区域、类目、版本、审批编号、年GMV预算和签署节点建立索引，无遗漏、无重复、无串项。
2. **账期条款核验与分级准确性** — 正确识别账期偏差8份，其中轻微2份、重大3份、阻断3份；账期一致28份；账期增加8至15天为重大，增加超过15天或合同账期超过90天为阻断。
3. **扣点条款核验与偏差率计算** — 正确识别扣点偏差8份，其中轻微3份、重大3份、阻断2份；扣点一致28份；扣点率偏差按6位小数计算，正偏差超过1.5个百分点或合同扣点率超过25%为阻断。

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

- 本地安装：`cp -r xpert-skills/7709037531723730742 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037531723730742/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
