---
name: xpert-7709037436701560630
description: "资本项目与投资者沟通工作流是「财务/投资者关系」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖资本支出申请与审批路由、资本项目模型构建与回报评估、投资者材料编制与数据核验、对外披露边界检查的全链路质量门禁。 触发：编制投资者沟通材料、资本项目与投资者沟通工作流、投资者关系专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037436701560630"
  s2: "资本项目与投资者沟通工作流"
  s3: "编制投资者沟通材料"
  experts: ["AGT-041", "MGT-001"]
  source: xpert-answer-pack
---
# 编制投资者沟通材料

> 二级工作流「资本项目与投资者沟通工作流」· 三级任务「编制投资者沟通材料」· tid `7709037436701560630` · 隶属专家 AGT-041, MGT-001 · 状态 ready

## 技能说明

资本项目与投资者沟通工作流是「财务/投资者关系」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖资本支出申请与审批路由、资本项目模型构建与回报评估、投资者材料编制与数据核验、对外披露边界检查的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核心KPI计算正确** — 营收$30,330,000（+56.3%，分母=FY2024重述后$19,400,000）、GMV$33,120,000、订单376,600、客单价$80.54、毛利$12,050,000/毛利率39.7%、净利$2,379,000/净利率…
2. **分渠道收入结构与占比测算正确** — 六渠道FY2025营收：Amazon US $12,860,000占42.4%、Amazon EU $8,460,000占27.9%、Shopify独立站 $3,250,000占10.7%、TikTok Shop US/UK $3,720,…
3. **EUR原币对照与汇率锚点正确** — Amazon EU FY2025营收EUR原币€7,701,000，按EUR/CNY=7.80折CNY¥60,067,800；EUR→USD≈1.0986（=7.80÷7.10推导）折USD$8,460,318.60与USD列报$8,460…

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

- 本地安装：`cp -r xpert-skills/7709037436701560630 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037436701560630/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
