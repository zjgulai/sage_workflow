---
name: xpert-7709037488292515638
description: " 触发：跟踪供应商交期、采购订单管理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488292515638"
  s2: "采购订单管理工作流"
  s3: "跟踪供应商交期"
  experts: ["AGT-015"]
  source: xpert-answer-pack
---
# 跟踪供应商交期

> 二级工作流「采购订单管理工作流」· 三级任务「跟踪供应商交期」· tid `7709037488292515638` · 隶属专家 AGT-015 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **监控范围与PO行主数据完整性** — 正确识别监控快照日2026-04-20、6家供应商、12个SKU、42行PO和42条物流ETA记录，逐行建立PO行号、PO号、供应商、SKU、数量、单价、承诺交期、需求日期、优先级和收货仓索引，无遗漏、无重复、无串行。
2. **验收事件归集与到货状态判定** — 正确汇总49条验收事件到PO行，逐行计算已收数量、收货事件数、首次到货日期、最近到货日期、开口数量和开口金额，并判定已齐套27行、部分到货7行、未到货8行。
3. **承诺交期vs实际到货偏差计算** — 已齐套行正确计算实际偏差=最近到货日期-承诺交期；未齐套行正确计算开口逾期=MAX(0,2026-04-20-承诺交期)、ETA偏差=最新ETA-承诺交期、监控偏差=MAX(ETA偏差,开口逾期,0)。已齐套平均实际偏差2.33天，最大监控…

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

- 本地安装：`cp -r xpert-skills/7709037488292515638 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488292515638/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
