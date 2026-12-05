---
name: xpert-7709037497002921771
description: " 触发：评估库存分配优先级、库存分配与调拨工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037497002921771"
  s2: "库存分配与调拨工作流"
  s3: "评估库存分配优先级"
  experts: ["AGT-017", "AGT-020"]
  source: xpert-answer-pack
---
# 评估库存分配优先级

> 二级工作流「库存分配与调拨工作流」· 三级任务「评估库存分配优先级」· tid `7709037497002921771` · 隶属专家 AGT-017, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **常规分配范围、对象完整性与场景区隔** — 正确识别本题是日常销售周期常规库存分配，评估期为2026-04-06至2026-05-03共28天；完整覆盖6个渠道、3个仓组、6个品类、36个渠道×品类分配对象、18个供给池和144行预测明细，并明确不引入大促锁定库存、峰值需求系数或物流…
2. **销量预测归集与需求金额测算** — 按附件02逐周汇总渠道×品类4周预测销量，并结合附件04常规价盘计算预测销售额和预测毛利贡献；总量必须为17,793标准件，预测销售额2,031,097.75元，预测毛利贡献634,520.35元。
3. **仓组可分配库存与覆盖周数测算** — 按现存可用+确认在途-质检冻结-常规预留-安全库存逐池计算可分配库存，合计12,268标准件；按池可分配库存÷池平均周需求计算覆盖周数，WH-EA×DIAPER覆盖周数恰=3.0000并判警戒覆盖。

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

- 本地安装：`cp -r xpert-skills/7709037497002921771 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037497002921771/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
