---
name: xpert-7709037385124335402
description: " 触发：复盘门店日经营结果、门店日常经营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037385124335402"
  s2: "门店日常经营工作流"
  s3: "复盘门店日经营结果"
  experts: ["AGT-025", "AGT-021"]
  source: xpert-answer-pack
---
# 复盘门店日经营结果

> 二级工作流「门店日常经营工作流」· 三级任务「复盘门店日经营结果」· tid `7709037385124335402` · 隶属专家 AGT-025, AGT-021 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **统计口径、时间基准与可比性假设正确** — 明确经营日为2025-11-08 10:00-22:00；净销售额为POS销售扣除即时促销扣减且不含事后退货；转化率=交易单数/进店客流、客单价=净销售额/交易单数、原始连带率=销售件数/交易单数、调整连带率=(销售件数-捆绑增量件数)/交…
2. **旗舰店日总核心指标复算正确** — 复算目标净销售360,000.00元、实际351,600.00元、差异-8,400.00元、达成率97.666667%；目标客流6,280、实际6,095、客流达成率97.054140%；目标交易1,151单、实际1,062单、交易达成率9…
3. **目标差异分解到时段并判断晚间回补** — 上午目标106,000.00元、实际87,000.00元、差异-19,000.00元、达成率82.075472%；下午目标128,000.00元、实际118,500.00元、差异-9,500.00元、达成率92.578125%；晚间目标12…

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

- 本地安装：`cp -r xpert-skills/7709037385124335402 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037385124335402/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
