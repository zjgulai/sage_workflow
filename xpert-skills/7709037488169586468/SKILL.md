---
name: xpert-7709037488169586468
description: "零售产品需求与发布工作流是「产品管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从业务需求分析、需求说明、开发跟踪、验收到发布的全链路，编排原子Skill并交付可追溯的产品交付物。 触发：跟踪产品开发状态、零售产品需求与发布工作流、商品经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488169586468"
  s2: "零售产品需求与发布工作流"
  s3: "跟踪产品开发状态"
  experts: ["AGT-009", "AGT-006"]
  source: xpert-answer-pack
---
# 跟踪产品开发状态

> 二级工作流「零售产品需求与发布工作流」· 三级任务「跟踪产品开发状态」· tid `7709037488169586468` · 隶属专家 AGT-009, AGT-006 · 状态 ready

## 技能说明

零售产品需求与发布工作流是「产品管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从业务需求分析、需求说明、开发跟踪、验收到发布的全链路，编排原子Skill并交付可追溯的产品交付物。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **工作线全覆盖与RAG总览完整性** — 对附件01全部4条工作线（WS-01~WS-04）逐一给出计划/实际进度、完成度偏差、逾期、RAG档位与趋势，无遗漏无新增
2. **完成度偏差计算正确（TG-02）** — 项目进度=Σ交付物权重×完成度%（权重10/15/30/20/15/10）；计划进度取计划完成度列、实际进度取实际完成度列；偏差=计划-实际
3. **逾期判定与滞后天数正确（TG-01）** — 逾期=计划完成日<2025-10-17且实际完成日为空且状态≠已完成；滞后天数=基准日-计划完成日；已完成晚于计划不计逾期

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

- 本地安装：`cp -r xpert-skills/7709037488169586468 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488169586468/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
