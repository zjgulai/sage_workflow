---
name: xpert-7709037541706190611
description: " 触发：评估供需方案财务影响、销售与运营计划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037541706190611"
  s2: "销售与运营计划工作流"
  s3: "评估供需方案财务影响"
  experts: ["AGT-016", "AGT-025"]
  source: xpert-answer-pack
---
# 评估供需方案财务影响

> 二级工作流「销售与运营计划工作流」· 三级任务「评估供需方案财务影响」· tid `7709037541706190611` · 隶属专家 AGT-016, AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **方案成本三段测算与行级勾稽** — 正确使用附件0245条方案行与附件03采购/产能/物流费率，逐行计算供给成本、物流成本、行成本合计，并按SKU归集采购成本864,878.57元、自有产能557,069.20元、外协产能1,287,684.17元、产能小计1,844,753…
2. **供需销量与增量销量测算** — 逐SKU计算可供总量、方案销量=min(需求,可供总量)、基线销量=min(需求,期初+常规在途)、增量销量=方案销量-基线销量；全公司方案销量57,796件、基线销量23,786件、增量销量34,010件，期末结余3,471件、增量库存3…
3. **毛利影响测算与成本倒挂识别** — 逐SKU计算增量收入、标准增量毛利、成本差异影响、净财务影响与净财务影响率；全公司增量收入3,914,966.25元、标准增量毛利1,701,919.36元、成本差异影响373,712.47元、净财务影响1,328,206.89元、净财务影…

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

- 本地安装：`cp -r xpert-skills/7709037541706190611 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037541706190611/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
