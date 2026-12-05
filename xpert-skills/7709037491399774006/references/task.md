---
title: 监控商品动销表现 题目卡片
doc_type: other
module: xpert
topic: task-7709037491399774006
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 监控商品动销表现 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037491399774006 |
| 行业 | 零售电商 |
| 二级Skill | 商品生命周期管理工作流 |
| 三级Skill | 监控商品动销表现 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby（棉朵（上海）母婴科技有限公司）商品运营条线：对 2026-01-05至2026-03-29 周度 SKU 级动销表现做高频监控。36 个 SKU 分畅销/长尾/新品三层，逐周核对期初/入库/销量/期末库存，计算动销率/周转天数/可售天数（断货预警）并按红/橙/黄分级，识别断货风险与滞销积压，输出预警归因与处置闭环建议。任务链路为批次索引→周度库存台账→指标口径确认→监控周指标计算→三级分级与综合评级→分层看板→边界判例→预警归因→处置闭环→勾稽校验。

meta 说明：本题为 wave_64 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 监控规模：36 个 SKU、432 个 SKU-周台账、141 个监控周 SKU-周；分层畅销12/长尾16/新品8。
- 综合评级：正常 12、黄 12、橙 5、红 4、豁免 3、不适用 0；合计 36 闭合。
- 断货预警：黄2/橙1/红1/正常32；断货预警SKU数4。
- 预警SKU：黄/橙/红 21 个；负补货缺口 2 个；期末零库存 1 个。
- 交付物公式：2280 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_监控批次与SKU主数据.xlsx、附件02_周度库存与销量台账.xlsx、附件03_动销监控指标口径与分级规则.xlsx、附件04_供应商补货参数与安全库存.xlsx、附件05_异常事件与业务备注登记.xlsx
- `deliverables/`（1）：棉朵BloomBaby_2026-01-05至2026-03-29周度商品动销监控报告.xlsx（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
