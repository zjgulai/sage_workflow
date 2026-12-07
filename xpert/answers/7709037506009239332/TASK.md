---
title: 核验客服政策口径 题目卡片
doc_type: other
module: xpert
topic: task-7709037506009239332
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 核验客服政策口径 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037506009239332 |
| 行业 | 零售电商 |
| 二级Skill | 客服知识与话术工作流 |
| 三级Skill | 核验客服政策口径 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 客服知识运营与售后体验联合核验组：退换货/质保政策 PB-2026-03 于 2026-03-01 生效后，对 42 条存量客服话术与知识条目做口径一致性核验。任务链路为批次索引→新政基准锁定→存量话术提取→退货/质保/运费/生效日/多渠道五维分级→阻断判例→整改闭环与复核SLA→万元口径纠偏准备金。

meta 说明：本题为 wave_57 T7 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 批次规模：42 条存量话术/知识条目；生效日工单证据 66 单，其中跨界 54 单、错误跨界 13 单。
- 综合分级：一致 14 条、轻微 12 条、重大 10 条、阻断 6 条；合计 42 闭合。
- 退货窗口偏差 9 条：轻微 4、重大 3、阻断 2。
- 质保承诺偏差 9 条：轻微 4、重大 3、阻断 2。
- 运费承担偏差 6 条；生效日过渡偏差 6 条；多渠道一致性偏差 7 条。
- 五维偏差项次 37 项；多维偏差条目 9 条；综合阻断 6 条，阻断维度命中 8 件。
- 整改闭环：闭环 18 条、整改逾期 9 条、复核逾期 4 条。
- 纠偏准备金：合计 0.60 万元；退货 0.15、质保 0.08、运费 0.37；金额勾稽差 0.00。
- 交付物公式：1477 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_政策更新核验批次总账.xlsx、附件02_新政政策基准台账.xlsx、附件03_存量话术知识条目提取台账.xlsx、附件04_偏差分级阻断整改SLA规则矩阵.xlsx、附件05_工单证据与整改登记索引.xlsx
- `deliverables/`（1）：棉朵BloomBaby_2026-03政策更新客服政策口径一致性核验报告.xlsx（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
