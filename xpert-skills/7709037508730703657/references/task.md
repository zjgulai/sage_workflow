---
title: 筛选高风险客户 题目卡片
doc_type: other
module: xpert
topic: task-7709037508730703657
status: draft
created: 2026-12-04
updated: 2026-12-04
owner: self
source: ai
---

# 筛选高风险客户 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037508730703657 |
| 行业 | 零售电商 |
| 二级Skill | 客户流失预警与召回工作流 |
| 三级Skill | 筛选高风险客户 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026Q1 全量会员流失风险评分卡：从会员主数据池 210 条记录中按账户状态过滤出 200 名有效会员，按六特征加权评分模型（沉睡天数/订单频次/客单价/累计消费/投诉记录/会员等级）逐会员评分并判定高/中/低风险等级，输出全量评分明细、分级统计与特征贡献分析。任务链路为池口径过滤→特征派生→分档评分→加权总分→阈值分级→分级统计→勾稽闭合。

meta 说明：本题为 wave_69 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- 会员池：210 条记录；有效评分 200 人、剔除 10 人（注销5/合并3/测试2）。
- 分级：高风险 22 人（11.000000%）、中风险 85 人（42.500000%）、低风险 93 人（46.500000%）。
- 边界判例：MB-0011总分=70.00；MB-0061总分=40.00；MB-0121总分=39.95；MB-0171总分=69.95。
- 经营口径：有效会员近12月消费合计 237599.53 元、累计消费合计 814401.20 元、投诉次数合计 140 次、未结投诉 58 次。
- 交付物公式：2421 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_客户流失预警工作流与评分卡参数.xlsx、附件02_会员主数据台账.xlsx、附件03_交易行为特征台账.xlsx、附件04_服务与投诉记录台账.xlsx、附件05_风险名单输出与行动规范.xlsx
- `deliverables/`（1）：棉朵BloomBaby_2026Q1会员流失风险评分卡与分级名单.xlsx（6 表，真实 Excel 公式+OOXML 缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94 行=70 rubric+24 其他）
- `attempt_input/`：不创建
