---
title: 监控实验运行质量 题目卡片
doc_type: other
module: xpert
topic: task-7709037487876935487
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 监控实验运行质量 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037487876935487 |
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

棉朵BloomBaby 会员体系长周期实验 EXP-MBR-2026-01：计划12周、最短8周，W01-W10进行周度运行质量巡检。任务链路为实验边界→周度分流稳定性→21天成熟期偏差→样本流失监测→竞品大促/平台规则变更/季节性外部冲击标注→五项质量评分→继续观察/暂停新增分流/提前终止建议。

meta 说明：本题为 wave_60 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 周度范围：10周；逐周建议为继续观察8周、暂停新增分流1周、提前终止1周。
- 累计暴露：对照组5395人、实验组5401人；最大分流偏差0.118765pp。
- W10成熟：应成熟7594人、完成测量7458人、成熟完成率98.209112%、成熟充足率155.333333%。
- W06严重质量门：成熟完成率87.952559%、周流失率1.058932%、护栏阻断5项、质量总分28。
- 外部冲击：W04竞品大促中冲击5天、W06平台规则变更高冲击3天、W08季节性低冲击7天。
- W07-W10效应差：4.534734/4.374440/4.300481/4.222132pp，范围0.312602pp。
- 21天复购GMV：对照组57.45万元、实验组68.81万元；金额勾稽差0.00元。
- 交付物公式：724个公式单元格，OOXML缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_实验设计与周度分流台账.xlsx、附件02_成熟样本测量台账.xlsx、附件03_样本流失事件明细.xlsx、附件04_外部冲击事件登记.xlsx、附件05_护栏指标与数据质量台账.xlsx
- `deliverables/`（1）：棉朵BloomBaby_EXP-MBR-2026-01会员体系长周期实验周度质量巡检报告.xlsx（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
