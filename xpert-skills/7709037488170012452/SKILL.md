---
name: xpert-7709037488170012452
description: "渠道战略与拓展工作流是「渠道与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖渠道合作条件评估、进入方案制定、盈利模型测算与合作审批的全周期渠道决策管理。 触发：评估渠道合作条件、渠道战略与拓展工作流、渠道战略专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488170012452"
  s2: "渠道战略与拓展工作流"
  s3: "评估渠道合作条件"
  experts: ["AGT-024", "AGT-025"]
  source: xpert-answer-pack
---
# 评估渠道合作条件

> 二级工作流「渠道战略与拓展工作流」· 三级任务「评估渠道合作条件」· tid `7709037488170012452` · 隶属专家 AGT-024, AGT-025 · 状态 ready

## 技能说明

渠道战略与拓展工作流是「渠道与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖渠道合作条件评估、进入方案制定、盈利模型测算与合作审批的全周期渠道决策管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **指标口径还原完整且正确** — 20个渠道均须完成10类还原指标，共200项；GMV、增长、贡献毛利、账期、履约、认证、风险、API和数据时效不得漏项
2. **五维加权评分计算正确** — D1~D5分别由两项还原分等权合成，再按25%/25%/20%/15%/15%加权；最高80.68、最低37.31、均值65.88
3. **贡献毛利与盈利质量还原正确** — 贡献毛利=毛利率-扣点-物流补贴-投放成本-退货损失；负毛利渠道2个，为C-12/C-16；D2均值53.49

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

- 本地安装：`cp -r xpert-skills/7709037488170012452 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488170012452/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
