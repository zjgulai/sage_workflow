---
name: xpert-7709037488290975542
description: "供应商寻源工作流是“采购与供应链”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“品类开发或补货需求触发”启动，编排原子Skill并交付“形成可审计的候选供应商清单与推荐结论”。 触发：检索候选供应商、供应商寻源工作流、采购专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488290975542"
  s2: "供应商寻源工作流"
  s3: "检索候选供应商"
  experts: ["AGT-014", "AGT-007"]
  source: xpert-answer-pack
---
# 检索候选供应商

> 二级工作流「供应商寻源工作流」· 三级任务「检索候选供应商」· tid `7709037488290975542` · 隶属专家 AGT-014, AGT-007 · 状态 ready

## 技能说明

供应商寻源工作流是“采购与供应链”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“品类开发或补货需求触发”启动，编排原子Skill并交付“形成可审计的候选供应商清单与推荐结论”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **三渠道并集去重合并正确** — 三渠道raw条目=50条（1688 21/展会 17/协会 12）；按USCC合并后为38家唯一供应商；双渠道覆盖10家（NW-01/02/07/08/09/15/18/21/25/27）、三渠道1家（NW-20）、重复条目12条
2. **L1品类匹配与门槛漏斗正确** — L1品类匹配20家（纺粘SSS/热风/热轧复合）；首败归因：G2区域4家（NW-11安徽/NW-12福建/NW-18河北/NW-19河南）、G3年限1家（NW-09）、G4资本1家（NW-10 499万）、G5证照2家（NW-13环评过期/…
3. **L2品类匹配与门槛漏斗正确** — L2品类匹配14家（水刺无纺布）；首败归因：G2区域1家（NW-29湖北）、G3年限1家（NW-30成立2023-06）、G4资本1家（NW-31 300万）、G5证照1家（NW-32吊销）、G6失信1家（NW-33）、G7佐证1家（NW-…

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

- 本地安装：`cp -r xpert-skills/7709037488290975542 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488290975542/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
