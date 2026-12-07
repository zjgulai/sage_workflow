---
title: 核验渠道合同条款 题目卡片
doc_type: other
module: xpert
topic: task-7709037531723730742
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 核验渠道合同条款 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037531723730742 |
| 行业 | 零售电商 |
| 二级Skill | 渠道战略与拓展工作流 |
| 三级Skill | 核验渠道合同条款 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 渠道法务与商务运营联合核验组：对 2026-Q1 渠道合同条款与审批条件一致性核验批次出具报告。批次共 36 份合同，覆盖平台电商、即时零售、内容电商、母婴专营和线下连锁。任务链路为合同索引→审批基准锁定→合同文本比对→账期/扣点/独家/违约四维偏差分级→签订阻断判例→整改SLA与用印控制→万元口径风险敞口。

meta 说明：本题为 wave_56 T8 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 批次规模：36 份合同；四维证据索引 144 项。
- 综合分级：一致 12 份、轻微 10 份、重大 8 份、阻断 6 份；合计 36 闭合。
- 账期偏差 8 份：轻微 2、重大 3、阻断 3。
- 扣点偏差 8 份：轻微 3、重大 3、阻断 2。
- 独家偏差 8 份：轻微 2、重大 3、阻断 3。
- 违约偏差 9 份：轻微 3、重大 3、阻断 3。
- 条款偏差项次 33 项；多维偏差合同 9 份；签订阻断判例 6 份，阻断维度命中 11 件。
- 风险敞口：合计 235.62 万元；扣点 22.49、账期 3.93、违约 209.20；金额勾稽差 0.00。
- 交付物公式：1043 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_渠道合同核验批次总账.xlsx、附件02_审批条件基准台账.xlsx、附件03_合同文本条款提取台账.xlsx、附件04_偏差分级与签订阻断规则矩阵.xlsx、附件05_渠道经营基数与条款证据索引.xlsx
- `deliverables/`（1）：棉朵BloomBaby_2026-Q1渠道合同条款一致性核验报告.xlsx（6表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
