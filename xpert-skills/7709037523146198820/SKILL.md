---
name: xpert-7709037523146198820
description: "国际履约工作流是「供应链与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖跨境订单履约路径规划、海外仓/FBA/直发路线选择、产能分配、成本测算与时效承诺管理的全生命周期决策。 触发：选择跨境履约路线、国际履约工作流、履约计划专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037523146198820"
  s2: "国际履约工作流"
  s3: "选择跨境履约路线"
  experts: ["AGT-019", "AGT-020"]
  source: xpert-answer-pack
---
# 选择跨境履约路线

> 二级工作流「国际履约工作流」· 三级任务「选择跨境履约路线」· tid `7709037523146198820` · 隶属专家 AGT-019, AGT-020 · 状态 ready

## 技能说明

国际履约工作流是「供应链与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖跨境订单履约路径规划、海外仓/FBA/直发路线选择、产能分配、成本测算与时效承诺管理的全生命周期决策。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **履约路线可行性核验（六约束）** — 对53个SKU×渠道市场组合逐单元核验三路线可行性：可行路线数分布0:6/1:18/2:22/3:7、可行格合计83；市场覆盖（R-OW仅US、R-FBA美英德、R-DROP四国）、时效（路线天数≤渠道承诺）、资质（未取得即阻断）、直发物理…
2. **渠道时效承诺匹配** — 10个渠道×市场前台承诺时效与三路线履约时效逐一匹配：分配明细49条全部时效余量≥0（达标），含余量=0边界案例；时效匹配表前台×路线组合判定（达标/不达标/不覆盖）正确
3. **产能约束与溢出分配** — 8个覆盖路线×市场产能上限全部不超载（超载违规=0）；FBA美英德、海外仓美国、直发巴西满载；美国26,300件三路线竞争全量分配零缺口，UK/DE/BR缺口正确识别；溢出分配9单元、拆分3单元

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

- 本地安装：`cp -r xpert-skills/7709037523146198820 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037523146198820/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
