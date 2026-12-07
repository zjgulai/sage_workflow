---
title: 评估传播增量效果 题目卡片
doc_type: other
module: xpert
topic: task-7709037529601298239
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 评估传播增量效果 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037529601298239 |
| 行业 | 零售电商 |
| 二级Skill | 整合营销传播工作流 |
| 三级Skill | 评估传播增量效果 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026-618整合传播campaign：曝光期 2026-06-01 至 2026-06-21，效果观察期 2026-06-01 至 2026-06-28。任务链路为统一7日点击归因窗口→matched-market 对照基线与反事实增量 GMV→分渠道 ROI 分层→新客增量与 CAC→品牌指标 DID→下一轮预算建议→归因跨界订单/基线污染/ROI 压线渠道判例。

meta 说明：本题为 wave_61 T7 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 城市设计：12 对 matched-market；有效配对 11 对，剔除 1 对（P07 深圳对照污染）。
- 增量 GMV：1600000.00 元；反事实 13863273.10 元；加权提升率 11.541286%。
- 有效花费与 ROI：花费 1314000.00 元；增量 ROI 1.217656；平台归因 ROAS 2.823440；归因高估 2.318750 倍。
- 新客与 CAC：增量新客 2199.835718 人；增量 CAC 597.32 元/新客，目标 620.00 元。
- 品牌指标：认知/考虑/意向 DID 分别为 7.005980/5.926379/4.044868 个百分点。
- 下一轮预算：建议 1314600.00 元，变动 600.00 元；金额勾稽差 0.00。
- 交付物公式：1765 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_618整合传播实验设计与评估规则.xlsx、附件02_城市周度经营与新客面板.xlsx、附件03_渠道花费与归因转化明细.xlsx、附件04_品牌指标追踪调研明细.xlsx、附件05_边界证据与预算约束.xlsx
- `deliverables/`（1）：棉朵BloomBaby_618整合传播campaign增量效果评估报告.xlsx（11表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
