---
title: 更新退货库存状态 题目卡片
doc_type: other
module: xpert
topic: task-7709037476781870884
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 更新退货库存状态 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037476781870884 |
| 行业 | 零售电商 |
| 二级Skill | 退货逆向履约工作流 |
| 三级Skill | 更新退货库存状态 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby（棉朵（上海）母婴科技有限公司）退货逆向履约仓回库上架状态机核验：对 2026-02-10 至 2026-03-31 批次 88 张 RMA 退货单、40 个 SKU（8 品类）做质检分级→可售回架/残品/报废/返修四态流转判定、处置一致性核验、SKU 库存台账更新（期末=期初+退货入账-出库）与盘点核对、逆向在途与滞留监控、四类异常核实，输出可审计 Excel 方案。

meta 说明：本题为 wave_70 T2 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。与 T3（换货/补发联动库存）区隔：本题聚焦回库上架状态机与台账更新，不涉及换货出库联动。

## 关键数字（tmp/stats.json 实算）

- 核验规模：88 张 RMA、40 个 SKU、8 品类；统计期 2026-02-10~2026-03-31，基准日 2026-04-03。
- 质检分级：A27 / B13 / C17 / D12 / 未检19。
- 当前状态：已回架可售25、已入残品16、已报废核销10、返修在制10、质检完成待处置8、仓内待质检6、逆向在途8、异常核实中5。
- 处置一致性：不一致 2 单（RMA-2026-038、RMA-2026-076）。
- 金额勾稽：实收成本 8,322.36 元 = 账面 5,895.34 + 报废损失 735.36 + 残品跌价 1,691.66，勾稽差 0.00 元。
- 账实核对：差异 SKU 4 个、差异单元格 4 个；退货管道占用 55 件。
- 交付物公式：2251 个公式单元格，OOXML 缓存值回读零误差，语义复核零误差。

## 产物清单

- `attachments/`（5）：附件01_退货逆向履约批次总账.xlsx、附件02_退货质检分级与处置规则.xlsx、附件03_退货单明细台账.xlsx、附件04_逆向物流与在途监控参数.xlsx、附件05_SKU库存台账与盘点.xlsx
- `deliverables/`（1）：棉朵BloomBaby_退货逆向履约回库上架状态机与库存台账更新方案.xlsx（6表，真实Excel公式+OOXML缓存）
- `tmp/`：gen_data.py、spec.json、stats.json + build_form_assets.py 产物（answer.json/rubrics_fill.json/form_extra.json/fill_task.js/upload_files.js，共 7 文件）
