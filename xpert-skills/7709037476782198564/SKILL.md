---
name: xpert-7709037476782198564
description: "资本项目与投资者沟通工作流是「财务/投资者关系」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖资本支出申请与审批路由、资本项目模型构建与回报评估、投资者材料编制与数据核验、对外披露边界检查的全链路质量门禁。 触发：核验投资者材料数据、资本项目与投资者沟通工作流、投资者关系专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037476782198564"
  s2: "资本项目与投资者沟通工作流"
  s3: "核验投资者材料数据"
  experts: ["AGT-041", "MGT-001"]
  source: xpert-answer-pack
---
# 核验投资者材料数据

> 二级工作流「资本项目与投资者沟通工作流」· 三级任务「核验投资者材料数据」· tid `7709037476782198564` · 隶属专家 AGT-041, MGT-001 · 状态 ready

## 技能说明

资本项目与投资者沟通工作流是「财务/投资者关系」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖资本支出申请与审批路由、资本项目模型构建与回报评估、投资者材料编制与数据核验、对外披露边界检查的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **逐条核验覆盖完整** — 对附件01全部18条主张逐条给出判定（通过/不通过/无法核验），无遗漏无合并
2. **确认收入口径与总量核验正确** — G01判通过（材料US$8,920,000 vs 复算US$8,916,494容差内）；G16判不通过并更正为US$2,849,788（2025Q4=10+11+12月合计）；期间口径FY2025=2025-01~12不得误用10个月或季度
3. **增长率同比口径正确** — G02判不通过并更正为+83.1%（8,916,494/4,869,732-1，分母=FY2024全年）；G06判通过（TT同比+206% vs 复算+206.41%）；订单同比+90.82%若引用须按151,092/79,181复算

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

- 本地安装：`cp -r xpert-skills/7709037476782198564 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037476782198564/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
