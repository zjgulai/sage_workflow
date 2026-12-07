---
title: 评估需求预测误差 题目卡片
doc_type: other
module: xpert
topic: task-7709037491400101686
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 评估需求预测误差 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037491400101686 |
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

棉朵BloomBaby（棉朵（上海）母婴科技有限公司）需求计划条线：对 2025-07至2025-12 月度 SKU 级预测误差做执行误差评估。37 个 SKU 分畅销/长尾/新品三层，逐月核对预测与实际销量，计算 MAPE/Bias 并分层汇总 WAPE，识别持续高估/低估等系统性偏差，输出误差归因与改进建议。任务链路为批次索引→原始销量台账→模型基线确认→可评估月判定→SKU级MAPE/Bias/评级/系统性偏差→分层WAPE→边界判例→误差归因→闭合校验。

meta 说明：本题为 wave_63 T6 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 评估规模：37 个 SKU、202 个 SKU-月；可评估月 171、冷启动豁免月 16、零销量月 15，三者闭合。
- 误差等级：优秀 10、良好 15、待改进 6、差 1、样本不足 2、不适用 3；合计 37 闭合。
- 系统性偏差：持续高估 12、持续低估 8、无系统性偏差 9、样本不足 5、不适用 3；合计 37 闭合。
- 分层 WAPE：畅销 17.181400%、长尾 22.990500%、新品 15.731700%、整体 17.957500%。
- 误差分解：可评估月 10768 件、冷启动月 440 件、零销量月 705 件；勾稽差 0。
- 交付物公式：1698 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_评估批次与SKU主数据.xlsx、附件02_月度预测与实际销量台账.xlsx、附件03_预测模型与版本说明.xlsx、附件04_误差指标与分层判例规则矩阵.xlsx、附件05_异常事件与业务备注登记.xlsx
- `deliverables/`（1）：棉朵BloomBaby_2025-07至2025-12月度SKU预测误差评估报告.xlsx（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
