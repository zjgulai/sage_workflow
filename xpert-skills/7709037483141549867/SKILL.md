---
name: xpert-7709037483141549867
description: "交易异常处理工作流是「交易与支付」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖订单支付状态核验、交易异常识别、处理规则匹配与升级处置的全链路交易风控管理。 触发：核验订单支付状态、交易异常处理工作流、支付运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037483141549867"
  s2: "交易异常处理工作流"
  s3: "核验订单支付状态"
  experts: ["AGT-040", "AGT-037"]
  source: xpert-answer-pack
---
# 核验订单支付状态

> 二级工作流「交易异常处理工作流」· 三级任务「核验订单支付状态」· tid `7709037483141549867` · 隶属专家 AGT-040, AGT-037 · 状态 ready

## 技能说明

交易异常处理工作流是「交易与支付」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖订单支付状态核验、交易异常识别、处理规则匹配与升级处置的全链路交易风控管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **四源数据全量勾稽与资金总额核算正确** — 62笔订单无遗漏完成OMS/网关(67行)/渠道/退款拒付(10行)四源勾稽；订单应收$8,265.00(¥58,681.50)、网关实扣$7,513.25(¥53,344.08)、已完成退款$784.00(¥5,566.40)、净实收$6…
2. **正常与异常总体划分及9笔边界正常单精准排除** — 正确划分正常36笔(58.1%)、异常26笔(41.9%)；精准排除3笔正常重试成功(ORD-BF-2527/2528/2529)、2笔≤$0.50尾差(ORD-BF-2530 +$0.35 / ORD-BF-2531 -$0.40)、2笔…
3. **渠道支付规则差异化适用正确** — 准确应用R-02渠道规则：Shopify PayPal 72h预授权过期(ORD-BF-2517) vs Stripe 168h(ORD-BF-2516过期/ORD-BF-2534有效)；TikTok 72h预授权过期(ORD-BF-251…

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

- 本地安装：`cp -r xpert-skills/7709037483141549867 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037483141549867/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
