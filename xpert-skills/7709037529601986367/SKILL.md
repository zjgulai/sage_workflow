---
name: xpert-7709037529601986367
description: "渠道战略与拓展工作流是「渠道与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖渠道合作条件评估、进入方案制定、盈利模型测算与合作审批的全周期渠道决策管理。 触发：制定渠道进入方案、渠道战略与拓展工作流、渠道拓展经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037529601986367"
  s2: "渠道战略与拓展工作流"
  s3: "制定渠道进入方案"
  experts: ["AGT-024", "AGT-025"]
  source: xpert-answer-pack
---
# 制定渠道进入方案

> 二级工作流「渠道战略与拓展工作流」· 三级任务「制定渠道进入方案」· tid `7709037529601986367` · 隶属专家 AGT-024, AGT-025 · 状态 ready

## 技能说明

渠道战略与拓展工作流是「渠道与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖渠道合作条件评估、进入方案制定、盈利模型测算与合作审批的全周期渠道决策管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **SKU分阶段筛选完整且规则正确** — 24个SKU必须全部判定且互斥分为P1首发8、P2条件9、P3暂缓7；P1名单为S-01/S-02/S-09/S-10/S-11/S-14/S-16/S-23
2. **SAR币种定价与单位经济计算正确** — 必须使用1 SAR=1.92 CNY、15% VAT、1.5%支付费率和目标边际18%；输出上市含税价、净销售、佣金、支付费、单件贡献、边际率
3. **价格竞争力与暂缓边界正确** — 上市价超竞品3%以上必须P3；S-04/S-07/S-18/S-19/S-20/S-21/S-22共7个低价或高合规SKU暂缓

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

- 本地安装：`cp -r xpert-skills/7709037529601986367 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037529601986367/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
