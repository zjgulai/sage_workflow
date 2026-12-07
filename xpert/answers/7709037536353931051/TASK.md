---
title: 评估需求预测误差 题目卡片
doc_type: other
module: xpert
topic: task-7709037536353931051
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 评估需求预测误差 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037536353931051 |
| 行业 | 零售电商 |
| 二级Skill | 需求预测工作流 |
| 三级Skill | 评估需求预测误差 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 需求计划委员会：2025Q4 季度需求预测误差复盘。三版本并行预测（V1 基线 / V2 季节修正 / V3 大促系数）覆盖 48 个 SKU×3 个月（2025-10 常规月 / 2025-11 双11版本切换月 / 2025-12 双12大促月）。任务链路为批次索引→版本参数锁定→预测实际明细→版本×月份类型分离评估→切换月双口径剔除→品类分层归因→边界判例→2026Q1参数调整清单。

meta 说明：本题为 wave_63 T7 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 批次规模：48 个 SKU×3 个月=144 个 SKU月；纳入有效评估 96 个SKU月（常规月48+大促月48），版本切换月 2025-11 剔除观察 48 个SKU月。
- 版本演进-常规月 MAPE：V1=0.030867、V2=0.018228、V3=0.022352。
- 版本演进-大促月 MAPE：V1=0.362519、V2=0.121756、V3=0.028957。
- 品类贡献度恰压线：V3×益智玩具=0.200000（20.000000%触发专项归因）。
- 金额绝对误差（纳入口径）：V1=44.41万元、V2=15.68万元、V3=5.29万元；金额勾稽差0.00。
- 交付物公式：2127 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_评估批次SKU主数据与版本台账.xlsx、附件02_模型版本参数台账.xlsx、附件03_SKU月度预测与实际销量台账.xlsx、附件04_品类结构与大促日历.xlsx、附件05_误差指标与评估规则矩阵.xlsx
- `deliverables/`（1）：棉朵BloomBaby_2025Q4需求预测误差季度复盘报告.xlsx（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
