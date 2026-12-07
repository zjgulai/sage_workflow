---
title: 评估搜索流量转化（站内搜索流量转化评估） 题目卡片
doc_type: other
module: xpert
topic: task-7709037546000551734
status: draft
created: 2026-12-04
updated: 2026-12-04
owner: self
source: ai
---

# 评估搜索流量转化（站内搜索流量转化评估） · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037546000551734 |
| 行业 | 零售电商 |
| 二级Skill | 搜索与站内流量运营工作流 |
| 三级Skill | 评估搜索流量转化 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 棉朵BloomBaby官方商城（APP+微信小程序+PC站）2026-09全月站内搜索流量转化评估：200个搜索词词级台账为事实源，按首次触点/首次触达/终端归因切分至48个落地页、5个搜索来源渠道、4个终端设备。任务链路为词级漏斗核算（搜索UV→曝光PV→点击PV/点击UV→订单→件数→金额）→词级三规则+页级两规则低效判定（恰压线口径）→四级归因与勾稽闭合→低效清单与优化建议。

meta 说明：本题为 wave_72 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- 词级台账：200 词（品牌16/品类52/属性56/场景30/长尾46）；页级 48 页；渠道 5 个；设备 4 个。
- 漏斗合计：搜索次数 694,049、搜索UV 396,989、曝光PV 3,280,228、点击PV 173,600、点击UV 147,051、订单 4,192 单、件数 6,252、金额 1,256,266.28 元。
- 整体比率：CTR 0.052923、CVR 0.028507、零结果率 0.055825、搜索UV→订单 0.010559。
- 低效识别：词级低效 31 词（W-LOW-01:18、W-LOW-02:8、W-LOW-03:8，命中规则总次数 34）；页级低效 2 页（P-LOW-01:2、P-LOW-02:1）。
- 勾稽：订单/件数/金额四级闭合差=0；UV类指标为各级去重口径不跨级加总。
- 交付物公式：4234 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_站内搜索流量词级明细台账.xlsx、附件02_低效流量判定规则与阈值.xlsx、附件03_页级渠道级设备级汇总台账.xlsx、附件04_基准指标与评估目标.xlsx、附件05_评估口径与数据勾稽说明.xlsx
- `deliverables/`（1）：棉朵BloomBaby_2026-09_站内搜索流量转化评估方案.xlsx（7 表，真实 Excel 公式+OOXML 缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94 行=70 rubric+24 其他）
- `attempt_input/`：不创建
