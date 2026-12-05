---
name: xpert-7709037451486990134
description: " 触发：跟踪订单最终交付、订单履约监控工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037451486990134"
  s2: "订单履约监控工作流"
  s3: "跟踪订单最终交付"
  experts: ["AGT-020"]
  source: xpert-answer-pack
---
# 跟踪订单最终交付

> 二级工作流「订单履约监控工作流」· 三级任务「跟踪订单最终交付」· tid `7709037451486990134` · 隶属专家 AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **追踪范围与明细台账完整性** — 正确识别本追踪期2026-01-01至2026-03-31共90天、4家渠道（自营配送/顺丰速运/中通快递/韵达速递）、10个省份、签收/妥投/拒收/未妥投4终态，派送明细记录共840条，逐条使用运单号、订单号、渠道、省份、承诺时效、发货/…
2. **三态闭环判定与妥投率核算** — 正确划分签收473票、妥投294票、拒收33票、未妥投在途40票四态，成功妥投=签收+妥投=767票，妥投率=767÷840=91.309524%，三态+在途合计=840闭合，未妥投不计入妥投分子。
3. **签收占比与拒收率核算** — 正确计算签收占比=签收÷成功妥投=473÷767=61.668840%并按≥60%判签收良好；拒收率=拒收÷发货件数=33÷840=3.928571%并按>4%判拒收正常，全公司拒收率未超阈值。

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

- 本地安装：`cp -r xpert-skills/7709037451486990134 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037451486990134/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
