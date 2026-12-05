---
name: xpert-7709037538740752169
description: "零售税务管理工作流是「财务法务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「税制规则收集与市场销售证据汇总」启动，编排税务义务识别、跨区域税差核对、风险事项跟踪与申报合规管理等原子Skill，交付「可审计的税务义务清单、税差核对结论与风险跟踪报告」。 触发：识别零售税务义务、零售税务管理工作流、税务专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037538740752169"
  s2: "零售税务管理工作流"
  s3: "识别零售税务义务"
  experts: ["AGT-042"]
  source: xpert-answer-pack
---
# 识别零售税务义务

> 二级工作流「零售税务管理工作流」· 三级任务「识别零售税务义务」· tid `7709037538740752169` · 隶属专家 AGT-042 · 状态 ready

## 技能说明

零售税务管理工作流是「财务法务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「税制规则收集与市场销售证据汇总」启动，编排税务义务识别、跨区域税差核对、风险事项跟踪与申报合规管理等原子Skill，交付「可审计的税务义务清单、税差核对结论与风险跟踪报告」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **证据范围与排除边界完整** — 识别销售证据63行，其中跨境B2C零售56行纳入、B2B企业团购7行排除；零售净销售额16,320,000.00元、排除净销售额294,000.00元，计数与金额均闭合。
2. **销售证据年化测算正确** — 按净销售额=不含税销售额-退款额、年化系数365/334实算；7区域年化净销售额合计17,834,730.54元，28行销售证据与平台结算勾稽差合计0.00元。
3. **税制门槛与nexus判定准确** — 6个区域触发义务：经济nexus+实体nexus3个、仅经济nexus2个、仅实体nexus1个、未触发1个；德国未触发。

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

- 本地安装：`cp -r xpert-skills/7709037538740752169 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037538740752169/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
