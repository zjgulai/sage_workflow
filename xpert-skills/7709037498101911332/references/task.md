---
title: 监控实验运行质量 题目卡片
doc_type: other
module: xpert
topic: task-7709037498101911332
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 监控实验运行质量 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037498101911332 |
| 行业 | 零售电商 |
| 二级Skill | 业务实验与因果评估工作流 |
| 三级Skill | 监控实验运行质量 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 在 APP商品详情-交易主链路 同一流量域内并行运行 12 个实验。任务链路为实验索引→用户×实验分配矩阵→16对互斥污染pair→同salt bucket冲突→12×12干扰矩阵→流量争夺与清洁样本→降权/暂停/重切流量处置。

meta 说明：本题为 wave_60 T6 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 快照：200 名域内用户，524 行用户×实验分配记录，人均并行 2.620000 个实验。
- 互斥污染：高污染 7 对、中污染 2 对、低污染 2 对、无污染 5 对；去重污染用户 121 人。
- bucket冲突：候选 15 对，冲突 9 对；高/中/低 = 5/3/1。
- 流量争夺：计划流量 254%、配置流量 262%、超出 8pp；实验视角污染暴露 347、清洁用户 177。
- 处置：暂停 2、重切 4、降权 1、监控 1、观察 4。
- 污染收入当量：合计 1.18 万元；金额勾稽差 0.00。
- 交付物公式：3646 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_并行实验登记与流量域台账.xlsx、附件02_互斥规则与污染分级处置矩阵.xlsx、附件03_用户实验曝光明细快照.xlsx、附件04_bucket分配与哈希配置台账.xlsx、附件05_实验处置约束与业务指标台账.xlsx
- `deliverables/`（1）：棉朵BloomBaby_2026-04并行实验互斥污染与流量争夺监控报告.xlsx（9表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
