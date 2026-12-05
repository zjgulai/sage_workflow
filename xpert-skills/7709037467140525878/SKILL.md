---
name: xpert-7709037467140525878
description: " 触发：汇总渠道需求计划、销售与运营计划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467140525878"
  s2: "销售与运营计划工作流"
  s3: "汇总渠道需求计划"
  experts: ["AGT-016", "AGT-025"]
  source: xpert-answer-pack
---
# 汇总渠道需求计划

> 二级工作流「销售与运营计划工作流」· 三级任务「汇总渠道需求计划」· tid `7709037467140525878` · 隶属专家 AGT-016, AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **需求汇总范围与明细台账完整性** — 正确识别本归集期2025-12至2026-03共4个归集月、5个常态渠道（天猫旗舰店/京东自营旗舰店/抖音商城/私域渠道/跨境渠道）、7个标准品类，渠道月度需求明细记录共140条，逐条使用单号、渠道、品类、月份、件数、均价、登记金额、复算金…
2. **需求金额口径与台账勾稽执行** — 正确执行金额口径：需求金额=需求件数×结算均价（ROUND_HALF_UP保留2位）；逐条核对台账登记金额与复算金额，差异≠0逐条列明并按复算口径更正；本期DQ-0001登记1,946,808.00元、复算1,946,880.00元、差-7…
3. **渠道维度需求汇总与波动判定** — 按5个渠道分别汇总四月需求件数、复算金额、渠道占比（件数口径）与三期环比，环比=当月件数÷上月件数-1保留6位小数；|环比|>20%判需求波动、恰=±20%判平稳；京东（3月+24.3243%）与抖音（2月-27.7778%、3月+92.3…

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

- 本地安装：`cp -r xpert-skills/7709037467140525878 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467140525878/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
