---
name: xpert-7709037519275118372
description: "内容选题与排期工作流是“内容营销与社媒运营”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“内容需求池就绪”启动，编排原子Skill完成选题评估、排期规划、冲突消解与发布执行，交付可复核的内容发布排期。 触发：制定内容发布排期、内容选题与排期工作流、内容运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037519275118372"
  s2: "内容选题与排期工作流"
  s3: "制定内容发布排期"
  experts: ["AGT-030"]
  source: xpert-answer-pack
---
# 制定内容发布排期

> 二级工作流「内容选题与排期工作流」· 三级任务「制定内容发布排期」· tid `7709037519275118372` · 隶属专家 AGT-030 · 状态 ready

## 技能说明

内容选题与排期工作流是“内容营销与社媒运营”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“内容需求池就绪”启动，编排原子Skill完成选题评估、排期规划、冲突消解与发布执行，交付可复核的内容发布排期。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **规则解析与窗口正确** — 正确采用RQ-001窗口(2025-10-01~10-31共31天覆盖ISO W40~W44)、RQ-002目标主题周约束(TW1~TW5日期范围)、RQ-005最早可发日=max(素材就绪日+制作周期,10-01)、RQ-006两阶段排序…
2. **假期节点规则执行** — RQ-004：①素材就绪日落10-01~10-05冻结期按10-06顺延(MP02/SQ06/DY06/XHS03共4条)；②促销引流属性在10-01~10-03全渠道禁发，已排14条促销引流全部避开
3. **目标主题周约束满足** — 每条已排期内容的排定日期∈其目标主题周范围(TW1=10-01~07/TW2=10-08~14/TW3=10-15~21/TW4=10-22~28/TW5=10-29~31)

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

- 本地安装：`cp -r xpert-skills/7709037519275118372 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037519275118372/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
