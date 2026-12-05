---
name: xpert-7709037458020896553
description: "客户体验洞察工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“客户反馈数据周期到达”启动，编排原子Skill完成反馈归集、指标核算、问题识别与改进建议，交付可复核的客户体验洞察结果。 触发：计算客户体验指标、客户体验洞察工作流、客户体验专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037458020896553"
  s2: "客户体验洞察工作流"
  s3: "计算客户体验指标"
  experts: ["AGT-038"]
  source: xpert-answer-pack
---
# 计算客户体验指标

> 二级工作流「客户体验洞察工作流」· 三级任务「计算客户体验指标」· tid `7709037458020896553` · 隶属专家 AGT-038 · 状态 ready

## 技能说明

客户体验洞察工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“客户反馈数据周期到达”启动，编排原子Skill完成反馈归集、指标核算、问题识别与改进建议，交付可复核的客户体验洞察结果。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径文件正确应用（时区/边界/单位/去重/剔除）** — 达标：正确应用附件05全部口径——工单/订单按渠道本地时间换算UTC归月（识别跨月边界记录）、剔除测试单152与垃圾邮件114、时间戳倒置不计入时效、MELI配送时效天×24换算、NPS按survey_period归属+客户去重+无效/内部…
2. **FRT均值/中位数/P90计算正确** — 达标：2026-01 FRT均值4.49h、中位数3.39h、P90 9.01h（允许±0.2h），FRT有效样本口径正确（剔除无首响、倒置、>720h异常）；不达标：数值偏差>0.4h或分母错误（含测试/垃圾单、含倒置记录、把处理中未响应…
3. **首次响应达标率与工单超时率正确** — 达标：首次响应达标率83.2%（±0.5pct，按各渠道SLA判定，分母=FRT有效样本）；工单超时率30.6%（±0.5pct，解决口径：解决超时+已关闭+处理中滞留超SLA，分母=有效工单）；指出Shopify独立站最弱。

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

- 本地安装：`cp -r xpert-skills/7709037458020896553 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037458020896553/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
