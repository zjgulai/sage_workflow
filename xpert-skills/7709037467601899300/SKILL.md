---
name: xpert-7709037467601899300
description: "供应商寻源工作流是“采购与供应链”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“品类开发或补货需求触发”启动，编排原子Skill并交付“形成可审计的候选供应商清单与推荐结论”。 触发：评估供应商供货能力、供应商寻源工作流、供应商质量工程师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467601899300"
  s2: "供应商寻源工作流"
  s3: "评估供应商供货能力"
  experts: ["AGT-014", "AGT-007"]
  source: xpert-answer-pack
---
# 评估供应商供货能力

> 二级工作流「供应商寻源工作流」· 三级任务「评估供应商供货能力」· tid `7709037467601899300` · 隶属专家 AGT-014, AGT-007 · 状态 ready

## 技能说明

供应商寻源工作流是“采购与供应链”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“品类开发或补货需求触发”启动，编排原子Skill并交付“形成可审计的候选供应商清单与推荐结论”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估口径正确** — 以附件01为准：近12月（2024-11~2025-10）FM-02出货203,000台全部来自A厂；2026年需求合计216,000台→常态月均18,000台/月、峰值月2026-11=28,000台；MB-01多基地口径覆盖A/B/C三…
2. **集中度风险量化正确** — 单基地出货占比=100%（203,000台全部A厂）；产能口径现状A厂占比100%，认证后A=24,000/52,740=45.5%；替代产能缺口：现状18,000台/月（100%缺口）→B达产后6,540台/月（覆盖63.7%）→B+C达…
3. **认证周期推导正确** — 五阶段=资料核验5wd+审厂10wd+打样2轮20wd+试产20wd+放行评审5wd=60wd=12周；B厂2025-11-03启动→2026-01-23放行；C厂改造60wd（2025-12-01起）+认证60wd=120wd=24周→2…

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

- 本地安装：`cp -r xpert-skills/7709037467601899300 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467601899300/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
