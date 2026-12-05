---
name: xpert-7709037497003888427
description: "交易异常处理工作流是「交易与支付」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖订单支付状态核验、交易异常识别、处理规则匹配与升级处置的全链路交易风控管理。 触发：匹配订单处理规则、交易异常处理工作流、订单分流专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037497003888427"
  s2: "交易异常处理工作流"
  s3: "匹配订单处理规则"
  experts: ["AGT-040", "AGT-037"]
  source: xpert-answer-pack
---
# 匹配订单处理规则

> 二级工作流「交易异常处理工作流」· 三级任务「匹配订单处理规则」· tid `7709037497003888427` · 隶属专家 AGT-040, AGT-037 · 状态 ready

## 技能说明

交易异常处理工作流是「交易与支付」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖订单支付状态核验、交易异常识别、处理规则匹配与升级处置的全链路交易风控管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **多币种折算与金额汇总准确** — 40笔订单逐单按EUR/CNY=7.80、MXN/CNY=0.41、USD/CNY=7.10折算CNY与USD；EU原币€4,481.50（¥34,955.70/$4,923.33）、MX原币MX$49,570.00（¥20,323.70/…
2. **R-01~R-10规则条件解析与100%覆盖** — 40笔订单全部匹配至R-01~R-10唯一胜出规则（覆盖率100%）：R-01(5)/R-02(4)/R-03(3)/R-04(3)/R-05(4)/R-06(4)/R-07(6)/R-08(4)/R-09(2)/R-10(5)；异常拦截2…
3. **首匹配优先级裁决与多规则冲突清单完整** — 准确识别全部27笔多规则冲突订单（67.5%），列出每笔全部候选规则并严格按Priority 1→10取最高优先级规则胜出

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

- 本地安装：`cp -r xpert-skills/7709037497003888427 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037497003888427/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
