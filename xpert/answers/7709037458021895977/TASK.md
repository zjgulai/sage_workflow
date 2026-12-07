---
title: 制定品牌传播主题 题目卡片
doc_type: other
module: xpert
topic: task-7709037458021895977
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 制定品牌传播主题 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037458021895977 |
| 行业 | 零售电商 |
| 二级Skill | 品牌定位与传播规划工作流 |
| 三级Skill | 制定品牌传播主题 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 品牌营销策略组：制定 2026 年 618 大促 campaign 主题。任务链路为节日心智借势→候选主题评分→竞品同期主题避让→主题与满减/赠品/会员日机制耦合→多渠道变体→效果预估。区隔：年度品牌大主题是全年贯穿的长期心智；本题是 2026-05-20 至 2026-06-18 的短周期大促 campaign 主题，转化导向并与促销机制耦合。

meta 说明：本题为 wave_58 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 对象范围：候选主题 12 个、竞品 8 个、促销机制 3 个、渠道 6 个、竞品避让矩阵 96 组。
- 主题决策：主主题“轻柔一夏，安心囤货季” 90.20 分；备选“柔软囤货，安心过夏天” 85.90 分、“好眠成长季，安心满减购” 84.10 分。
- 入围门槛通过 4 个；直接撞题候选 2 个；主主题最高语义相似度 50.000000%。
- 机制耦合：满减/赠品/会员日归因占比 52.000000%/27.000000%/21.000000%；加权转化提升 11.490000%，机制GMV勾稽差 0.00 元。
- 渠道变体：6/6 字数通过、6/6 机制耦合通过；满减露出 4 渠道、赠品 2、会员 3。
- 效果预估：GMV 6314877.76 元，订单 22638 单，增量GMV 1361357.76 元，GMV目标达成率 101.852867%，总投入ROI 3.33 倍。
- 交付物公式：754 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_618大促业务目标与促销机制输入.xlsx、附件02_618节日心智与品牌资产证据.xlsx、附件03_候选主题池与评审原始输入.xlsx、附件04_竞品同期主题与避让规则.xlsx、附件05_渠道约束与效果预测基准.xlsx
- `deliverables/`（1）：棉朵BloomBaby_2026-618大促campaign主题制定报告.xlsx（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
