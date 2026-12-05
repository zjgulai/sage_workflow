---
title: 核验商品原产地信息 题目卡片
doc_type: other
module: xpert
topic: task-7709037446131175209
status: draft
created: 2026-11-28
updated: 2026-11-28
owner: self
source: ai
---

# 核验商品原产地信息 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037446131175209 |
| 行业 | 零售电商 |
| 二级Skill | 关务与贸易合规工作流 |
| 三级Skill | 核验商品原产地信息 |
| 对应岗位 | 待领题后回填（spec-pending） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 中 |
| 联网/时限 | 否/否 |
| Rubric | 10 条 |
| 提示词 | ~520 字 |
| 豆包实验 | 未实测（待领取后按 SUBMISSION_SOP 流程） |

## 产物清单

- `attachments/`（5）：附件01_原产地核验规则.xlsx, 附件02_待核验商品清单.xlsx, 附件03_BOM与物料来源明细.xlsx, 附件04_产地证明文件台账.xlsx, 附件05_物流运输与税率表.xlsx
- `deliverables/`（1）：商品原产地核验报告.xlsx（7 sheet：核验总览/SKU原产资格判定/BOM与VNM明细/证明文件核验/直接运输核验/关税影响测算/处置与口径说明）
- `simulation/`：（未生成）
- `doubao_output/`：（无实测交付物）
- `tmp/`：spec.json / gen_data.py / stats.json / build 产物

## 关键数字（stats.json 可复算）

- 12 SKU：原产确认8 / 有条件确认2 / 不享受协定税率1 / 不得申报优惠1
- 8 份证明文件：有效3 / 待补证4 / 无效1（D-07 声明造假）
- 申报货值 3,984,000 元；享受资格货值 3,300,000 元；节税 378,480 元；不享受 684,000 元按 MFN 多缴 73,680 元
