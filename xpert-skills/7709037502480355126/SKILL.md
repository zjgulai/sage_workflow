---
name: xpert-7709037502480355126
description: " 触发：制定商品召回方案、商品安全事件与召回工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037502480355126"
  s2: "商品安全事件与召回工作流"
  s3: "制定商品召回方案"
  experts: ["AGT-018", "AGT-044"]
  source: xpert-answer-pack
---
# 制定商品召回方案

> 二级工作流「商品安全事件与召回工作流」· 三级任务「制定商品召回方案」· tid `7709037502480355126` · 隶属专家 AGT-018, AGT-044 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **批次树与扩散边界正确** — 明确根因链PRE-260108-B（43.2kg，活性物5.8%）→IB-BS300-260112-A（7,200kg）→BS300-260115A-L1 11,520瓶与L2 12,480瓶→线上13,950/门店5,750/经销商4,3…
2. **产量、销售与库存勾稽正确** — 24,000瓶=已售16,800+未售7,200；未售7,200=前端可售4,090+仓内封存2,110+在途1,000；已售对应14,200订单和13,856名独立消费者；已售分渠道线上10,200/门店4,200/经销商2,400
3. **风险评估H×E×P推导正确** — 使用检测与反馈推导：菌落总数均值1,280CFU/ml（限值≤500）、霉菌酵母菌180CFU/ml（限值≤100）、8/8不合格、致病菌未检出；不良反馈87=红痒74+眼部刺激9+门诊4；报告率0.628%，5倍低估修正3.14%；H=3…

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

- 本地安装：`cp -r xpert-skills/7709037502480355126 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037502480355126/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
