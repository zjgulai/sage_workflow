---
name: xpert-7709037508731195177
description: " 触发：跟踪订单最终交付、订单履约监控工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037508731195177"
  s2: "订单履约监控工作流"
  s3: "跟踪订单最终交付"
  experts: ["AGT-020"]
  source: xpert-answer-pack
---
# 跟踪订单最终交付

> 二级工作流「订单履约监控工作流」· 三级任务「跟踪订单最终交付」· tid `7709037508731195177` · 隶属专家 AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **末端派送异常件追踪范围与明细台账完整性** — 正确识别本追踪期2026-01-01至2026-03-31共90天、8个末端派送网点、7个商品品类、3条处置路径、4种终局状态，异常件明细记录共112条，逐条使用异常单号、订单号、件编号、网点编码/名称、城市、品类编码/品类、货值金额、首次…
2. **时效损耗天数与金额核算口径执行** — 逐条按时效损耗天数=终局完成日-承诺送达日（负值按0计）、时效损耗金额=货值金额×时效损耗天数×0.5%/天（ROUND_HALF_UP保留2位）复算，仅闭合件（妥投签收/退回仓入库/取消关闭）计入损耗，处理中件不计损耗天数与金额。
3. **三路处置流转统计与路径-终局状态一致性** — 按二次派送/改派/退回仓三路分别统计异常件数、未闭合件数、闭合件数、货值合计、时效损耗天数/金额合计与平均损耗天数；校验退回仓件终局状态∈{退回仓入库,取消关闭}，改派/二次派送件终局状态∈{妥投签收,退回仓入库,取消关闭}，任意路径可处于…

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

- 本地安装：`cp -r xpert-skills/7709037508731195177 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037508731195177/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
