---
name: xpert-7709037446718132004
description: " 触发：跟踪支付差异关闭、支付对账与差错工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446718132004"
  s2: "支付对账与差错工作流"
  s3: "跟踪支付差异关闭"
  experts: ["AGT-040"]
  source: xpert-answer-pack
---
# 跟踪支付差异关闭

> 二级工作流「支付对账与差错工作流」· 三级任务「跟踪支付差异关闭」· tid `7709037446718132004` · 隶属专家 AGT-040 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **跟踪范围与案件台账完整性** — 正确识别双11对账差异案件132件、5个支付通道、7类差异、5个责任方、3类差异方向，逐条使用案件编号、类型、渠道、金额、方向、发生日、发现日、责任方、账龄、状态、首次关闭日、凭证三单号、证据链、关闭条件、复核人、重开标记建立索引，无遗漏、…
2. **时间口径、状态机与恰压线判定** — 正确执行时间口径：发生日∈2026-11-01~11-15、发现日∈2026-11-16~11-24、基准日2026-12-05、账龄=基准日-发现日；状态=已关闭/处理中，重开标记=是的案件为处理中且保留首次关闭日；逾期=处理中且账龄>1…
3. **渠道维度关闭指标测算** — 按5个支付通道分别汇总案件数、已关闭数、关闭率（6位小数）、平均关闭时长（1位小数）、逾期数、重开数、重开率、差异金额合计、已闭合金额、未闭合金额，并给出正常/存在逾期/关闭率偏低判定。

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

- 本地安装：`cp -r xpert-skills/7709037446718132004 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446718132004/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
