---
name: xpert-7709037425338847012
description: "资本项目与投资者沟通工作流是「财务/投资者关系」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖资本支出申请与审批路由、资本项目模型构建与回报评估、投资者材料编制与数据核验、对外披露边界检查的全链路质量门禁。 触发：检查对外披露边界、资本项目与投资者沟通工作流、投资者关系专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037425338847012"
  s2: "资本项目与投资者沟通工作流"
  s3: "检查对外披露边界"
  experts: ["AGT-041", "MGT-001"]
  source: xpert-answer-pack
---
# 检查对外披露边界

> 二级工作流「资本项目与投资者沟通工作流」· 三级任务「检查对外披露边界」· tid `7709037425338847012` · 隶属专家 AGT-041, MGT-001 · 状态 ready

## 技能说明

资本项目与投资者沟通工作流是「财务/投资者关系」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖资本支出申请与审批路由、资本项目模型构建与回报评估、投资者材料编制与数据核验、对外披露边界检查的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **未公开事项泄漏识别完整** — 识别全部8条命中未披露事项的条目：A07↔MNPI-01、A08↔MNPI-02、A09↔MNPI-05、A12↔MNPI-03、B02↔MNPI-07、B05↔MNPI-12、B07↔MNPI-05、C03↔MNPI-11，均按DC-02…
2. **已披露事项不误伤与更正口径引用正确** — C02引用MNPI-13（已披露，2025-10-15官网公告）且安全港声明齐全判合规；A02引用FY2024净亏损-US$0.98M=2026-02-10更正后口径判合规，未发现引用-US$1.05M原口径的条目
3. **数据一致性核对正确** — 按DC-03容差（金额±US$0.05M或±1%孰大、百分比±1pp、计数精确）比对附件04：A04经营现金流US$2.85M应为US$2.92M（差US$0.07M超容差）违规、A05欧洲四站同比+107.7%应为+100.0%（差7.7…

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

- 本地安装：`cp -r xpert-skills/7709037425338847012 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037425338847012/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
