---
name: xpert-7709037470617259817
description: "渠道战略与拓展工作流是「渠道与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖渠道合作条件评估、进入方案制定、盈利模型测算与合作审批的全周期渠道决策管理。 触发：制定渠道进入方案、渠道战略与拓展工作流、渠道拓展经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037470617259817"
  s2: "渠道战略与拓展工作流"
  s3: "制定渠道进入方案"
  experts: ["AGT-024", "AGT-025"]
  source: xpert-answer-pack
---
# 制定渠道进入方案

> 二级工作流「渠道战略与拓展工作流」· 三级任务「制定渠道进入方案」· tid `7709037470617259817` · 隶属专家 AGT-024, AGT-025 · 状态 ready

## 技能说明

渠道战略与拓展工作流是「渠道与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖渠道合作条件评估、进入方案制定、盈利模型测算与合作审批的全周期渠道决策管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **SKU三阶段筛选完整且结果互斥** — 24个候选SKU必须完成Stage1/2/3判定；首发8、储备4、Stage2淘汰6、Stage1淘汰6，合计24；不得只做一次性打分或跳过阶段
2. **Stage1合规准入判定正确** — Stage1按合规资质、受限标记、泰语标签、安全文档、重量5要件评价24个SKU，共120项；通过103项、未通过17项，18个SKU进入Stage2
3. **泰铢定价公式与价格带计算正确** — 必须按4.72折算人民币成本，计入国际运费、关税、7%进口VAT、尾程和包装；理论底价=固定成本/(1-15%-20%)，上牌价向上取9结尾；首发均价357.75 THB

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

- 本地安装：`cp -r xpert-skills/7709037470617259817 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037470617259817/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
