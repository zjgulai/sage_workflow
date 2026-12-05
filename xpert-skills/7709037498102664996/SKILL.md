---
name: xpert-7709037498102664996
description: "单位经济性分析工作流是「经营分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖单位经济指标口径定义、分渠道/分客群价值测算、获客成本对比与预算决策支持的全流程分析。 触发：定义单位经济性口径、单位经济性分析工作流、经营分析师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037498102664996"
  s2: "单位经济性分析工作流"
  s3: "定义单位经济性口径"
  experts: ["AGT-003", "AGT-041"]
  source: xpert-answer-pack
---
# 定义单位经济性口径

> 二级工作流「单位经济性分析工作流」· 三级任务「定义单位经济性口径」· tid `7709037498102664996` · 隶属专家 AGT-003, AGT-041 · 状态 ready

## 技能说明

单位经济性分析工作流是「经营分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖单位经济指标口径定义、分渠道/分客群价值测算、获客成本对比与预算决策支持的全流程分析。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **8项跨境UE v2.0核心指标口径定义完整准确** — 完整给出UE-01~UE-08的分子/分母公式、月度锁价汇率折算规则、纳入排除边界、权威数据源与v2.0版本标识（含剔税净营收、到岸关税净COGS、履约成本率、单均CM2、纯新客CAC、净ROAS、盈亏平衡ROAS、汇兑敏感性后12M CL…
2. **多口径冲突识别与三部门裁决准确完整** — 覆盖附件01全部15条跨部门冲突（CF-01~CF-15），每条均给出「采纳/合并/废止」明确裁决（采纳8/合并2/废止5）、对应CB规则编号与财务经营依据
3. **跨境汇税费与科目归属边界执行到位（CB-01~04）** — 严格执行2025-10锁价汇率(USD 7.10/EUR 7.80/GBP 9.15/MXN 0.41)；13%出口退税¥149,600.00冲减COGS；头程¥232,000.00与关税MPF ¥240,525.00入COGS；PayPa…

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

- 本地安装：`cp -r xpert-skills/7709037498102664996 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037498102664996/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
