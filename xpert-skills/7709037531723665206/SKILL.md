---
name: xpert-7709037531723665206
description: "业务实验与因果评估工作流是「数据与决策」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「业务决策需要因果证据」启动，编排实验假设定义、样本量与功效测算、指标显著性检验、因果解读与放量决策的原子Skill，交付可复算、可审计的实验评估结论。 触发：定义业务实验假设、业务实验与因果评估工作流、数据分析师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037531723665206"
  s2: "业务实验与因果评估工作流"
  s3: "定义业务实验假设"
  experts: ["AGT-035"]
  source: xpert-answer-pack
---
# 定义业务实验假设

> 二级工作流「业务实验与因果评估工作流」· 三级任务「定义业务实验假设」· tid `7709037531723665206` · 隶属专家 AGT-035 · 状态 ready

## 技能说明

业务实验与因果评估工作流是「数据与决策」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「业务决策需要因果证据」启动，编排实验假设定义、样本量与功效测算、指标显著性检验、因果解读与放量决策的原子Skill，交付可复算、可审计的实验评估结论。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **多实验backlog任务边界理解正确** — 必须覆盖12个候选实验的组合排序、门禁与排期；不得只设计单一实验，也不得输出实验结束后的显著性检验结论
2. **实验假设结构化生成完整** — 12项均须包含目标人群、单变量干预、主指标、基线率、MDE目标率、机制、证伪条件与护栏；干预不得混入多变量
3. **ICE评分与排序正确** — 逐项使用ICE=Impact×Confidence×Ease；全量顺序为E01(320)、E05(294)、E06(294)、E07(288)、E03(288)、E02(252)、E04(225)、E08(225)、E11(210)、E12…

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

- 本地安装：`cp -r xpert-skills/7709037531723665206 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037531723665206/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
