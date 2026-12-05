---
name: xpert-7709037467139198774
description: "客户体验洞察工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“客户反馈数据周期到达”启动，编排原子Skill完成反馈归集、指标核算、问题识别与改进建议，交付可复核的客户体验洞察结果。 触发：计算客户体验指标、客户体验洞察工作流、客户体验专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467139198774"
  s2: "客户体验洞察工作流"
  s3: "计算客户体验指标"
  experts: ["AGT-038"]
  source: xpert-answer-pack
---
# 计算客户体验指标

> 二级工作流「客户体验洞察工作流」· 三级任务「计算客户体验指标」· tid `7709037467139198774` · 隶属专家 AGT-038 · 状态 ready

## 技能说明

客户体验洞察工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“客户反馈数据周期到达”启动，编排原子Skill完成反馈归集、指标核算、问题识别与改进建议，交付可复核的客户体验洞察结果。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与窗口应用正确（剔除/换算/去重/分母）** — 达标：正确应用附件05全部口径——MELI工单时间戳+6h换算UTC、剔除测试单81与垃圾邮件60、时间戳倒置不计入时效样本、NPS按周内同customer_id仅保留首次、CSAT双来源分开统计且同order_ref保留最新、退货按申请日…
2. **工单时效指标计算正确** — 达标：有效工单量W-1=560/W0=838/W+1=652；FRT均值4.96/7.79/5.51h、中位数4.65/7.38/5.22h、P90 8.73/13.93/9.48h；首响达标率96.2%/78.8%/94.4%（按各渠道S…
3. **NPS计算正确** — 达标：NPS=W-1=36/W0=14/W+1=37；有效样本213/235/221；Promoters(9-10)/Passive(7-8)/Detractors(0-6)构成正确（如W0=102/63/70）；说明周内同客户去重；给出分…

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

- 本地安装：`cp -r xpert-skills/7709037467139198774 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467139198774/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
