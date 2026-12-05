---
title: 分析客户采购需求 题目卡片
doc_type: other
module: xpert
topic: task-7709037446717542180
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 分析客户采购需求 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037446717542180 |
| 行业 | 零售电商 |
| 二级Skill | 关键客户销售工作流 |
| 三级Skill | 分析客户采购需求 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending）；平台能力选项数量/顺序以领取时为准 |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby（棉朵（上海）母婴科技有限公司）大客户销售分析组：面向母婴快消渠道拓展首批30家潜在大客户，做新客采购需求分析。任务链路为批次索引→历史订单画像（12个月宽表）→需求预测（基准月均×趋势钳制×季节系数）→风险三维分级→合作S/A/B/C分级→首单/账期/复核建议→边界判例与金额勾稽。

meta 说明：本题为 wave_65 T1 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- 批次规模：30 家潜在大客户；12个月窗口 2025-07~2026-06；预测目标月 2026-07。
- 合作分级：S级8、A级5、B级8、C级9；合计 30 闭合。
- 风险分级：高6、中10、低14；合计 30 闭合。
- 预测置信度：高17、中6、低7。
- 需求预测：2026-07预测件数合计 52,002 件；预测金额合计 2329520.00 元。
- 首单建议：首单量合计 22,372 件；首单金额合计 1002559.00 元。
- 下滑预警 2 家；数据月数≤6 5 家。
- 金额勾稽：预测金额合计=S+A+B+C级预测金额合计，勾稽差 0.00 元。
- 交付物公式：1383 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_潜在大客户批次总账与属性台账.xlsx、附件02_历史月度采购明细台账.xlsx、附件03_需求预测与季节口径规则.xlsx、附件04_首次合作分级与建议规则矩阵.xlsx、附件05_客户证据与跟进登记索引.xlsx
- `deliverables/`（1）：棉朵BloomBaby_首批潜在大客户采购需求分析首次合作建议报告.xlsx（7表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
