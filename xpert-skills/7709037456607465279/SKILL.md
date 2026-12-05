---
name: xpert-7709037456607465279
description: "关键客户销售工作流是“销售与渠道管理”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“关键客户线索或续约机会出现”启动，编排原子Skill并交付“完成方案、报价、合同和回款计划”。 触发：制定客户销售方案、关键客户销售工作流、关键客户销售经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037456607465279"
  s2: "关键客户销售工作流"
  s3: "制定客户销售方案"
  experts: ["AGT-025", "AGT-036"]
  source: xpert-answer-pack
---
# 制定客户销售方案

> 二级工作流「关键客户销售工作流」· 三级任务「制定客户销售方案」· tid `7709037456607465279` · 隶属专家 AGT-025, AGT-036 · 状态 ready

## 技能说明

关键客户销售工作流是“销售与渠道管理”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“关键客户线索或续约机会出现”启动，编排原子Skill并交付“完成方案、报价、合同和回款计划”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **客户机会测算口径与结果正确** — 2家客户均须按店级门店数×单店年目标汇总潜在机会，乘目标份额得目标合同额；C1=692,000.00×25%=173,000.00、C2=1,875,000.00×35%=656,250.00
2. **SKU组合分档与需求分摊正确** — 20个SKU分A/B/C档（6/9/5）；组合权重=客户品类权重×SKU品类内权重；年需求金额=合同额×组合权重、件数=金额/单价
3. **供给校验（合计峰值）正确** — 两客户合计峰值月需求=Σ客户(年需求件数×峰值月占比)对月产能核验；C1峰值系数0.1125、C2峰值系数0.10，P2放量期重叠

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

- 本地安装：`cp -r xpert-skills/7709037456607465279 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037456607465279/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
