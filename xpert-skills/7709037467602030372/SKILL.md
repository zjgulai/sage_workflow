---
name: xpert-7709037467602030372
description: "供应商准入工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「新供应商准入申请提交」启动，编排主数据建档、合规资质核验、准入结论判定与台账登记等原子Skill，交付「可审计的供应商主数据与准入结论」。 触发：记录供应商准入结论、供应商准入工作流、供应商开发专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467602030372"
  s2: "供应商准入工作流"
  s3: "记录供应商准入结论"
  experts: ["AGT-014", "AGT-018"]
  source: xpert-answer-pack
---
# 记录供应商准入结论

> 二级工作流「供应商准入工作流」· 三级任务「记录供应商准入结论」· tid `7709037467602030372` · 隶属专家 AGT-014, AGT-018 · 状态 ready

## 技能说明

供应商准入工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「新供应商准入申请提交」启动，编排主数据建档、合规资质核验、准入结论判定与台账登记等原子Skill，交付「可审计的供应商主数据与准入结论」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **KPI分子分母与加权得分准确** — 汇总附件02十二月明细：出库订单240,000、妥投231,400、时效内妥投212,500、出库件数612,000、破损2,081、账单行18,000、差错130；四项实绩为96.417%/0.340%/91.832%/0.722%，分档…
2. **不通过判定链完整且不得改成条件通过** — 证据完整率60/60=100%；加权得分67.0<80；破损率0.340%>0.30%、时效达成率91.832%<92%两项红线触发；按RV-07判年度复评不通过
3. **评审表决、登记字段与台账状态正确** — 5名委员4票同意不通过、1票弃权、0票反对，关务合规委员同意，RV-08表决有效；按RF-01~12登记REV-LSP-2025-01、APV-REV-2025-001、LSP-BW01、评价期、得分、红线、表决、结论、状态、切换服务商、切…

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

- 本地安装：`cp -r xpert-skills/7709037467602030372 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467602030372/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
