---
title: 配置门店商品范围 题目卡片
doc_type: other
module: xpert
topic: task-7709037467139804982
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 配置门店商品范围 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037467139804982 |
| 行业 | 零售电商 |
| 二级Skill | 门店开业筹备工作流 |
| 三级Skill | 配置门店商品范围 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 棉朵BloomBaby浦东标准店（MD-STD-001）2026-03-20 开业的标准型全品类门店：从总部 SKU 主数据池 480 个 SKU 中圈定商品范围，覆盖六项入选规则、8 品类配比与缺口、品类内三段定价带、五区陈列动线容量与总部下放清单核验。任务链路为批次索引→规则判定→配比/价带核算→动线分配→下放核验→经营测算→勾稽闭合。

meta 说明：本题为 wave_66 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- SKU 池：480 个（8 品类）；入选 391 个、剔除 89 个；例外纳入 2 个。
- 品类配比：缺口 3 个、超额 3 个、达标 2 个；偏差最大 5.21pp。
- 定价带：结构偏差 2 项；动线：预警 2 个、超容 0 个、总体利用率 88.863636%。
- 下放清单 24 个全入选；例外动线调整 2 个。
- 经营测算：月销量 51624 件、月销售额 750.92 万元、月毛利额 194.28 万元、月成本额 556.65 万元；勾稽差 0.00。
- 交付物公式：5182 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_门店开业筹备批次总账.xlsx、附件02_标准店商品配置规范.xlsx、附件03_总部SKU主数据台账.xlsx、附件04_门店履约与陈列证据台账.xlsx、附件05_总部下放清单与动线规范.xlsx
- `deliverables/`（1）：棉朵BloomBaby_棉朵BloomBaby浦东标准店全品类商品范围配置方案.xlsx（7 表，真实 Excel 公式+OOXML 缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94 行=70 rubric+24 其他）
- `attempt_input/`：不创建
