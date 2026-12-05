---
name: xpert-7709037536355012395
description: "渠道战略与拓展工作流是「渠道与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新渠道/新市场尽调评估、合作条件核验、盈利模型测算、进入方案制定与渠道合作审批提交的完整拓展链路。 触发：提交渠道合作审批、渠道战略与拓展工作流、渠道拓展经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037536355012395"
  s2: "渠道战略与拓展工作流"
  s3: "提交渠道合作审批"
  experts: ["AGT-024", "AGT-025"]
  source: xpert-answer-pack
---
# 提交渠道合作审批

> 二级工作流「渠道战略与拓展工作流」· 三级任务「提交渠道合作审批」· tid `7709037536355012395` · 隶属专家 AGT-024, AGT-025 · 状态 ready

## 技能说明

渠道战略与拓展工作流是「渠道与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新渠道/新市场尽调评估、合作条件核验、盈利模型测算、进入方案制定与渠道合作审批提交的完整拓展链路。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **扣点变化影响测算正确** — 逐渠道计算当前/拟议扣点金额与扣点增量；扣点增量成本合计258408.00元
2. **账期资金成本与固定费影响正确** — 资金成本=净销售额/365×账期天数×6%；账期增量成本48213.62元，固定费增量151000.00元
3. **五维评分计算正确** — 盈利30%、增长20%、服务15%、战略15%、协同20%；综合总分均值66.30、最低13.74、最高88.63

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

- 本地安装：`cp -r xpert-skills/7709037536355012395 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037536355012395/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
