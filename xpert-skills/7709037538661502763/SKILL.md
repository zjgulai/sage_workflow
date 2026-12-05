---
name: xpert-7709037538661502763
description: "渠道战略与拓展工作流是「渠道与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新渠道/新市场尽调评估、合作条件核验、盈利模型测算、进入方案制定与渠道合作审批提交的完整拓展链路。 触发：提交渠道合作审批、渠道战略与拓展工作流、渠道拓展经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037538661502763"
  s2: "渠道战略与拓展工作流"
  s3: "提交渠道合作审批"
  experts: ["AGT-024", "AGT-025"]
  source: xpert-answer-pack
---
# 提交渠道合作审批

> 二级工作流「渠道战略与拓展工作流」· 三级任务「提交渠道合作审批」· tid `7709037538661502763` · 隶属专家 AGT-024, AGT-025 · 状态 ready

## 技能说明

渠道战略与拓展工作流是「渠道与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新渠道/新市场尽调评估、合作条件核验、盈利模型测算、进入方案制定与渠道合作审批提交的完整拓展链路。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **渠道合作条件评估与评分完整准确** — 12家均须完成经济贡献30分、结算风险20分、进场费负担15分、铺货组合20分、组合协同15分；总分序列为90.00/79.71/84.10/82.55/70.33/91.00/72.15/66.01/36.74/36.40/80.23/2…
2. **月度经济性与进场费结构复算正确** — 逐家复算出货额、成本、毛利、扣点、扣点后贡献、固定/开户/条码/陈列四类进场费、摊销和资金成本；正向组合出货额10210804.50元、风险调整贡献1018207.62元
3. **硬性否决条件逐项核查正确** — H1/H2/H3/H4/H5逐项核查；命中为1/1/1/0/0，合计3次、影响3家；C09账期100天、C10扣点38.000000%、C11排他要求定位准确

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

- 本地安装：`cp -r xpert-skills/7709037538661502763 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037538661502763/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
