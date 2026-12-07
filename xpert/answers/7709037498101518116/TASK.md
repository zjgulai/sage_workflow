---
title: 评估库存分配优先级 题目卡片
doc_type: other
module: xpert
topic: task-7709037498101518116
status: draft
created: 2026-12-04
updated: 2026-12-04
owner: self
source: ai
---

# 评估库存分配优先级 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037498101518116 |
| 行业 | 零售电商 |
| 二级Skill | 库存分配与调拨工作流 |
| 三级Skill | 评估库存分配优先级 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby（棉朵（上海）母婴科技有限公司）618大促保障分配：对8个渠道/仓组分配单元、6个重点品类、48条需求库存明细，按大促锁定库存、峰值需求、物流截仓时效、缺货损失四因子评估优先级，并用中央柔性库存池输出大促保障分配序列。本场景与同波 T5 日常销售周期常规分配明确区隔。

meta 说明：本题为 wave_78 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 规模：8个分配单元、6个品类、48条需求库存明细、中央柔性池30,200件。
- 需求库存：峰值需求115,898件、当前保障75,170件、初始缺口41,587件。
- 分配结果：本轮分配30,200件、剩余缺口11,387件、分配后保障105,370件。
- 缺货损失：初始2,215,227.00元、剩余627,377.00元、压降1,587,850.00元、压降率71.678900%、金额勾稽差0.00元。
- 序列：AU03>AU01>AU08>AU02>AU06>AU04>AU05>AU07；S级2、A级3、B级2、C级1。
- 状态：全额补足30行、部分补足6行、未补足11行、锁量自足1行。
- 边界：AU05/CARE峰值需求166.5→167件且零缺口；AU08/AU03/AU02/AU01命中24/48/72/96小时截仓恰压线。
- 公式：1283个公式单元格，OOXML缓存值回读零误差，语义复核零误差。

## 产物清单

- `attachments/`（5）：附件01_大促保障分配任务总账.xlsx、附件02_渠道仓组峰值需求预测台账.xlsx、附件03_大促锁定库存与柔性库存池台账.xlsx、附件04_物流截仓时效与仓组能力台账.xlsx、附件05_分配优先级判定规则与缺货损失口径.xlsx
- `deliverables/`（1）：棉朵BloomBaby_618大促保障分配优先级底稿.xlsx（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
