---
title: 采集目标市场价格（欧洲四国含税价跨站采集与VAT剔除净价对标） 题目卡片
doc_type: other
module: xpert
topic: task-7709037497003478827
status: draft
created: 2026-12-01
updated: 2026-12-01
owner: self
source: ai
---

# 采集目标市场价格 · 欧洲四国含税价跨站采集与VAT剔除净价对标 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037497003478827 |
| 行业 | 零售电商 |
| 二级Skill | 跨境价格与汇率工作流 |
| 三级Skill | 采集目标市场价格 |
| 对应岗位 | 待领题后回填（spec-pending） |
| 状态 | 待领取（答案包已生成，spec-pending） |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（rubrics10 为加分项） |
| 豆包实验 | 未实测（待领取后按 SUBMISSION_SOP 流程） |

## 产物清单

- `attachments/`（5）：附件01_欧洲10SKU基准与规格口径表.xlsx, 附件02_欧洲四国多平台原始采价明细44条.xlsx, 附件03_欧洲汇率与分国别品类VAT税率表.xlsx, 附件04_平台会员活动与链接库存校验表.xlsx, 附件05_欧洲跨站采价清洗与窜货预警口径.xlsx
- `deliverables/`（1）：欧洲四国跨站采价清洗与净价对标台账.xlsx（6 sheet：对标总览/全量样本清洗与标准化明细/分SKU分位与国家对标汇总/窜货预警与税差假象判例/定向补采清单/口径与数据血缘说明）
- `tmp/`：spec.json / gen_data.py / stats.json / rubrics_fill.json / form_extra.json / fill_task.js / upload_files.js

## 关键数字（stats.json 可复算）

- 规模：2025-11-14 欧洲泛欧定价对齐前跨站采价复盘（有效窗口 2025-11-08~2025-11-14）；覆盖棉朵BloomBaby 10 个母婴 SKU 在 DE/FR/IT/UK 四国 12 个站点（Amazon DE/FR/IT/UK 及本土垂类站 Windeln.de/BabyOne.de/Vertbaudet.fr/Aubert.fr/Prenatal.it/Bimbostore.it/Mamas&Papas UK/Boots UK）共 44 条原始采集样本。
- 汇率与 VAT（EUR-01）：EUR/CNY=7.80、GBP/CNY=9.15 → 锁定交叉汇率 `GBP/EUR=1.1731`；标准 VAT 为 DE 19%/FR 20%/IT 22%/UK 20%，特殊 VAT 为 DE 辅食 7%/FR 辅食 5.5%/IT 辅食 10%/UK 安全座椅 5%/UK 睡袋服饰与辅食 0%；按 `不含税净价 = 含税EUR ÷ (1 + VAT) × (统一换算基数 ÷ 实采装量)` 标准化。
- 脏数据清洗（EUR-03）：剔除 8 条（缺货高挂 `OUT_OF_STOCK_SPIKE`: P06/P18；超期快照 `STALE_SNAPSHOT`: P10/P40；翻新二手 `REFURBISHED_USED`: P17/P31；币种错标 `CURRENCY_MISLABEL`: P26/P35），保留 36 条有效样本（含 P11 窗口边界、P32 低库存 3 件保留、P12 受限会员回退 `€17.40+€2.90=€20.30`）。
- 分国别样本与分位（PERCENTILE.INC）：DE 有效 14/15（P25/P50/P75=4.26/14.31/56.64）、FR 有效 10/11（4.30/15.60/24.80）、UK 有效 10/11（4.34/14.21/54.84）、IT 有效 2/7（8.55/13.87/19.19，`<3` 条触发国家补采）。
- 跨国 >12% 窜货预警（4 个）：`BS-300`（23.2%，泛欧 23.2%+英欧 21.5%）、`SW-01`（17.3%，英欧 UK vs IT 零税率放大）、`CS-200`（15.9%，英欧 UK vs DE 5% VAT 放大）、`NB-DB01`（14.4%，英欧 UK vs FR）；其余 6 个 SKU ≤12%（含 `FC-400` 含税差 14.2%→除税差 10.9% 税差假象消除，`FM-02` 有效仅 2 条且差 5.7%）。
- 定向补采清单（9 项）：P0（`FM-02×IT`）、P1（IT 其余 7 个缺失 SKU）、P2（`FM-02×FR`）。

## 备注

- P2题：`meta_hit=false`；`skill_desc` / `roles` / `ability_options` 留空，`ability` 为占位串，`ability_pick=[]`，领题后回填。
- 与同 s3 姊妹题强制差异化：T2（`7709037446717214500`）做北美纯 USD 常规日销与隐性券/订阅价清洗；T7（`7709037502481452854`）做东南亚 SG/MY/TH 三币种大促与日常双价带采集；本题（T5）聚焦欧洲四国 EUR/GBP 双币种、分国别品类 VAT 剔除净价对标、Prime 与垂类会员对齐及 >12% 跨国窜货预警与 <3 条国家补采。
- 本题不创建 `attempt_input/`；未做豆包实测。
