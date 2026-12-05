---
name: xpert-7709037531723075382
description: "商品质量标准工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品质量标准从指标定义、风险识别、标准编制、发布审批到复审触发的全生命周期管理。 触发：发布商品质量标准、商品质量标准工作流、质量标准专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037531723075382"
  s2: "商品质量标准工作流"
  s3: "发布商品质量标准"
  experts: ["AGT-018"]
  source: xpert-answer-pack
---
# 发布商品质量标准

> 二级工作流「商品质量标准工作流」· 三级任务「发布商品质量标准」· tid `7709037531723075382` · 隶属专家 AGT-018 · 状态 ready

## 技能说明

商品质量标准工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品质量标准从指标定义、风险识别、标准编制、发布审批到复审触发的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **现行企标盘点完整** — 对附件02全部8份现行企标给出处置动作，动作分布为修订3/沿用1/合并1组/新建1/废止维持2，无遗漏无错配
2. **合并判定正确** — 正确识别QS-WASH-2023Q4+QS-SKN-2022Q4→QS-WASH-2026Q1合并，并说明指标重叠依据（pH/防腐体系/微生物限度/有效成分）
3. **新建与废止判定正确** — 识别QS-PUB-2026Q1为无旧标准对应的新建公共层标准；识别QS-PPR-2020Q3（绘本已停售）与QS-PPB-2019Q4（口水巾标准已废止但品类在售）均维持废止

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

- 本地安装：`cp -r xpert-skills/7709037531723075382 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037531723075382/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
