---
name: xpert-7709037467139329846
description: "资本项目与投资者沟通工作流是「财务/投资者关系」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖资本支出申请与审批路由、资本项目模型构建与回报评估、投资者材料编制与数据核验、对外披露边界检查的全链路质量门禁。 触发：检查对外披露边界、资本项目与投资者沟通工作流、投资者关系专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467139329846"
  s2: "资本项目与投资者沟通工作流"
  s3: "检查对外披露边界"
  experts: ["AGT-041", "MGT-001"]
  source: xpert-answer-pack
---
# 检查对外披露边界

> 二级工作流「资本项目与投资者沟通工作流」· 三级任务「检查对外披露边界」· tid `7709037467139329846` · 隶属专家 AGT-041, MGT-001 · 状态 ready

## 技能说明

资本项目与投资者沟通工作流是「财务/投资者关系」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖资本支出申请与审批路由、资本项目模型构建与回报评估、投资者材料编制与数据核验、对外披露边界检查的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **未公开事项泄漏识别完整** — 识别全部9条命中未披露事项且越级的条目：T-06↔MNPI-01、T-07↔MNPI-03、T-08↔MNPI-08、P-06↔MNPI-09、P-07↔MNPI-04、P-11↔MNPI-08、P-12↔MNPI-02、D-03↔MNPI…
2. **受众访问级别匹配不误伤** — P-10波兰自建仓（MNPI-03，NDA级未披露）在NDA受众Presentation中判合规（同一事实在teaser T-07判违规）；P-09的BB-1000V2（MNPI-06，NDA级）与泰国站（MNPI-11已披露）合规；D-0…
3. **数据一致性核对正确** — 按RD-03容差（金额±$0.05M或±1%从宽取孰大、百分比±1pp、计数±1）比对附件04：T-04"Amazon US收入US$11.1M占45%"应为US$9.86M/40.1%违规（差US$1.24M＞容差US$0.0986M、占…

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

- 本地安装：`cp -r xpert-skills/7709037467139329846 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467139329846/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
