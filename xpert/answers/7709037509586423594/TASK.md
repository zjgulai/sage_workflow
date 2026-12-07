---
title: 监控商品动销表现 题目卡片
doc_type: other
module: xpert
topic: task-7709037509586423594
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 监控商品动销表现 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037509586423594 |
| 行业 | 零售电商 |
| 二级Skill | 商品生命周期管理工作流 |
| 三级Skill | 监控商品动销表现 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 商品动销复盘组：2026-09 月度商品动销健康度复盘，对 60 个在售 SKU 做 ABC 分层（畅销/平销/滞销）+ 动销率/周转/毛利贡献三维健康度评分 + 滞销预警升级（L1/L2/L3）与处置闭环跟踪。任务链路为 SKU 总账索引→历史销售锁定→分层阈值与评分规则→三维得分与健康等级→滞销预警升级→处置闭环与 SLA→类目聚合→边界判例→复盘报告。

meta 说明：本题为 wave_64 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 复盘规模：60 个在售 SKU；6 个类目各 10 个。
- ABC 分层：A类 12、B类 30、C类滞销 18；合计 60 闭合。
- 健康度分级：健康 14、亚健康 8、预警 38；合计 60 闭合。
- 经营规模：销售额 1597205.00 元、销售成本 995679.00 元、毛利 601526.00 元、库存成本 1713856.80 元；金额勾稽差 0。
- 滞销预警：18 个 C 类滞销 SKU；L1 6、L2 9、L3 3；滞销库存成本 440104.20 元。
- 处置闭环：已闭环 6、逾期闭环 1、处置中 4、处置逾期 1、观察中 6。
- 交付物公式：1285 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_商品动销月度经营总账.xlsx、附件02_ABC分层与健康度评分规则矩阵.xlsx、附件03_月度销售序列与去年同期对照.xlsx、附件04_滞销处置与预警登记索引.xlsx、附件05_类目经营基准与预警口径.xlsx
- `deliverables/`（1）：棉朵BloomBaby_2026-09商品动销健康度复盘报告.xlsx（6表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
