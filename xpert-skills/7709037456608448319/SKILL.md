---
name: xpert-7709037456608448319
description: "智能补货工作流是“需求计划、库存与补货”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“库存位置达到补货触发条件”启动，编排原子Skill并交付“形成并执行受约束补货建议”。 触发：计算库存目标水位、智能补货工作流、商品计划师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037456608448319"
  s2: "智能补货工作流"
  s3: "计算库存目标水位"
  experts: ["AGT-016"]
  source: xpert-answer-pack
---
# 计算库存目标水位

> 二级工作流「智能补货工作流」· 三级任务「计算库存目标水位」· tid `7709037456608448319` · 隶属专家 AGT-016 · 状态 ready

## 技能说明

智能补货工作流是“需求计划、库存与补货”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“库存位置达到补货触发条件”启动，编排原子Skill并交付“形成并执行受约束补货建议”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **测算范围与输入闭合正确** — 必须覆盖24个SKU、3仓、5渠道，目标水位表恰360行，仓品复算和补货建议各恰72行，销量单元格恰4320个
2. **需求统计与安全库存公式正确** — 每个组合必须复算12周均值、样本标准差、需求波动系数调整后波动、保护期、需求方差和安全库存；安全库存必须同时包含需求波动与交期波动
3. **SKU×仓×渠道目标水位表正确** — 目标水位必须按CEILING(保护期需求均值+安全库存,1)输出整数件，360行合计85268件；渠道合计为天猫目标24041件、京东目标22671件、抖音目标19250件、私域目标8325件、跨境目标10981件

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

- 本地安装：`cp -r xpert-skills/7709037456608448319 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037456608448319/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
