---
title: 清洗商品销量历史 题目卡片
doc_type: other
module: xpert
topic: task-7709037473922748223
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 清洗商品销量历史 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037473922748223 |
| 行业 | 零售电商 |
| 二级Skill | 需求预测工作流 |
| 三级Skill | 清洗商品销量历史 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 需求计划数据治理组：2023-01至2025-12 共36个月、10个SKU的月度销量历史清洗，处理缺失值（断货期/新品爬坡/系统漏采）、异常值（录入错误/一次性大单）、退货冲正与口径还原（毛销vs净销、件数vs金额），输出清洗后基线序列+清洗规则命中台账。任务链路为覆盖矩阵→规则基准锁定→原始提取→缺失/异常/口径/退货四类清洗→基线序列→命中台账→勾稽校验。

meta 说明：本题为 wave_63 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 网格规模：360 个单元格（10 SKU×36 月）；在售 316、未上市 44、缺失 10、正常上报 306；计入基线 316。
- 命中台账：69 行；MISS-01断货5、MISS-02未上市44、MISS-03爬坡2、MISS-04漏采3；OUT-01录入1、OUT-02大单3、OUT-03恰压线1、OUT-04无证据1；CAL-01净销2、CAL-02金额2、CAL-03未标注1、CAL-04列错位1；RET-01冲正1、RET-02恰压线1、RET-03无证据1。
- 大单剔除：3 个事件共 1060 件；退货冲正：1 个月共 100 件。
- 清洗后基线：毛销 145,469 件/12442505.00 元，退货 5,664 件/584324.80 元，净销 139,805 件/11858180.20 元；三口径勾稽差均为 0。
- 交付物公式：3541 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_销量历史批次总账.xlsx、附件02_清洗规则与口径基准.xlsx、附件03_原始销量提取明细.xlsx、附件04_异常与事件证据台账.xlsx、附件05_复核分派与数据血缘索引.xlsx
- `deliverables/`（1）：棉朵BloomBaby_2023-2025三年销量清洗基线报告.xlsx（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
