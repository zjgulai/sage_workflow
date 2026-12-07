---
title: 配置门店商品范围 题目卡片
doc_type: other
module: xpert
topic: task-7709037497002889003
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 配置门店商品范围 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037497002889003 |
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

棉朵BloomBaby「宝宝秋冬暖护成长季」季节主题快闪店（运营周期70天）：对56个候选SKU中48个入选SKU做商品范围配置核验——类目配比、定价带、季节适配、生命周期（上新/主推/退场）、主题陈列动线、撤场清仓计划与清仓损益。任务链路为候选池索引→规则基准锁定→排期事实整理→五维分级→类目配比集合口径→恰压线判例→清仓损益实算→整改闭环与复核SLA。

meta 说明：本题为 wave_66 T7 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 批次规模：候选池56个、入选48个SKU；运营周期70天（2026-11-02~2027-01-10）。
- 综合分级：一致20、轻微12、重大10、阻断6；合计48闭合。
- 五维偏差：适配9、定价带7、生命周期9、陈列8、清仓9；偏差项次42，多维偏差11个。
- 类目配比：6品类中一致4、轻微1、重大1。
- 清仓损益：净损益14706.50元，净损益率7.712700%，勾稽差0.00元。
- 整改闭环：闭环18、整改逾期7、复核逾期2。
- 交付物公式：1445个公式单元格，OOXML缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_主题店SKU候选池与入选总账.xlsx、附件02_主题店经营规则基准台账.xlsx、附件03_入选SKU生命周期陈列清仓排期台账.xlsx、附件04_分级判定与清仓测算规则矩阵.xlsx、附件05_销售预测与门店运营证据.xlsx
- `deliverables/`（1）：棉朵BloomBaby_宝宝秋冬暖护成长季主题店商品范围配置核验报告.xlsx（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
