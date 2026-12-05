---
name: xpert-7709037410340310803
description: "国际履约工作流是\"跨境电商与国际贸易\"下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从\"跨境订单生成\"启动，编排原子Skill并交付\"订单完成出口、干线、清关与末端交付\"。 触发：选择跨境履约路线、国际履约工作流、跨境电商运营"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037410340310803"
  s2: "国际履约工作流"
  s3: "选择跨境履约路线"
  experts: ["AGT-019", "AGT-020"]
  source: xpert-answer-pack
---
# 选择跨境履约路线

> 二级工作流「国际履约工作流」· 三级任务「选择跨境履约路线」· tid `7709037410340310803` · 隶属专家 AGT-019, AGT-020 · 状态 ready

## 技能说明

国际履约工作流是"跨境电商与国际贸易"下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从"跨境订单生成"启动，编排原子Skill并交付"订单完成出口、干线、清关与末端交付"。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **FBA/本地仓/直发三层分配正确** — 按RS-03与附件01在库可发上限分配：FBA合计5,450件（US 2,780+DE 1,450+UK 1,220，逐行不超过各行FBA在库可发件数）；WH在仓4,300件；直发溢出1,510件；例外120件；总量闭合11,380件
2. **WH三线产能缺口与渠道优先级溢出** — WH-US需求2,840件(=Amazon US MFN 800+TikTok 720+独立站1,320)>产能1,400→Amazon MFN 800占满、TikTok分得600件溢出120件(轻小BF-150)、独立站分配0全量1,32…
3. **溢出路线选择与时效核验** — 按路由决策表：TikTok US溢出→RT-D-US2 FedEx(6天≤10)；独立站US溢出→RT-D-US1 DHL(7~10天≤12/14)；Shopify EU溢出FW-80×UK→RT-D-UK1(8天≤12，DDP含VAT)；…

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

- 本地安装：`cp -r xpert-skills/7709037410340310803 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037410340310803/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
