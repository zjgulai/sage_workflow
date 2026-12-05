---
title: 制定渠道进入方案 题目卡片
doc_type: other
module: xpert
topic: task-7709037500567965483
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 制定渠道进入方案 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037500567965483 |
| 行业 | 零售电商 |
| 二级Skill | 渠道战略与拓展工作流 |
| 三级Skill | 制定渠道进入方案 |
| 对应岗位 | 渠道拓展经理、海外运营经理、渠道战略专员、市场进入经理、商业分析专员、增长策略经理 |
| 状态 | 待领取 |
| 能力选择 | SKU分阶段筛选 \|\|\| 泰铢定价计算 \|\|\| 预算分项分配 \|\|\| 月度节奏排布 \|\|\| Gate与风险方案输出 [5/5] |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby计划进入印度尼西亚市场，采用Tokopedia+TikTok Shop双平台。预测周期为2025-12-01至2026-05-31，覆盖2026年斋月与开斋节。任务链路为24个SKU三阶段筛选→IDR统一定价→双平台预算分配→斋月错位月度排布→跨境物流倒排→Gate与量化风险方案。

## 与同波其他题区隔

- 本题是**印尼Tokopedia+TikTok Shop双平台、IDR币种**。
- T1是泰国Shopee泰铢单平台，本题不是单平台定价题。
- T3是沙特noon、SAR币种、阿语本地化与高温合规，本题不是阿语本地化题。
- 本题核心差异为双平台预算分配、斋月2月/3月节奏错位、印尼跨境物流重量/尺寸/液体/入仓缓冲约束。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- SKU漏斗：候选24个；阶段一通过19、阶段二通过15、最终入选12；剔除12个，闭合差0。
- 入选SKU：SKU01、SKU02、SKU03、SKU04、SKU05、SKU06、SKU07、SKU08、SKU09、SKU10、SKU11、SKU12。
- 需求与GMV：54,600件；GMV IDR 3,289,870,000.00，Tokopedia IDR 1,649,490,000.00、TikTok Shop IDR 1,640,380,000.00。
- 预算：总额IDR 396,000,000；Tokopedia IDR 198,548,283（50.138455%）、TikTok Shop IDR 197,451,717（49.861545%），闭合差0。
- 节奏：Tokopedia峰值2026-02，TikTok Shop峰值2026-03；2月需求差9.000000%、3月需求差14.000000%。
- 物流与Gate：组合物流成本率19.366206%；活跃线路最小缓冲4天；总体决策有条件进入。
- 交付物：8个工作表，公式1920个，OOXML缓存1920个，回读零误差；公式语义独立复算最大误差2.7755575615628914e-17。

## 产物清单

- `attachments/`（5）：附件01_进入任务书与决策规则.xlsx、附件02_SKU候选池与合规标签.xlsx、附件03_双平台费率预算与斋月参数.xlsx、附件04_跨境物流线路与约束.xlsx、附件05_平台活动日历与风险登记.xlsx
- `deliverables/`（1）：印尼双平台渠道进入方案.xlsx（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
