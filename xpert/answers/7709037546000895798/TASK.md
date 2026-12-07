---
title: 处理消费者数据请求（疑难DSR升级处置） 题目卡片
doc_type: other
module: xpert
topic: task-7709037546000895798
status: draft
created: 2026-11-28
updated: 2026-11-28
owner: self
source: ai
---

# 处理消费者数据请求 · 疑难DSR升级处置 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037546000895798 |
| 行业 | 零售电商 |
| 二级Skill | 消费者与数据合规工作流 |
| 三级Skill | 处理消费者数据请求 |
| 对应岗位 | 待领题后回填（spec-pending） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 中 |
| 联网/时限 | 否/否 |
| Rubric | 10 条 |
| 豆包实验 | 未实测（待领取后按 SUBMISSION_SOP 流程） |

## 产物清单

- `attachments/`（5）：附件01_疑难DSR升级处置规则.xlsx, 附件02_升级疑难件台账.xlsx, 附件03_身份与监护核验材料.xlsx, 附件04_数据资产与留存义务对照表.xlsx, 附件05_法域与SLA口径表.xlsx
- `deliverables/`（1）：疑难DSR升级处置决定报告.xlsx（7 sheet：处置总览/逐件处置决定/身份与监护核验/数据范围与携带清单/法定留存与删除范围/时限测算表/复核与口径说明）
- `tmp/`：spec.json / gen_data.py / stats.json / build 产物

## 关键数字（stats.json 可复算）

- 10件升级疑难件：准予3 / 部分准予5 / 补证后准予1 / 驳回1；CN-PIPL 7件 / EU-GDPR 3件
- 身份核验：通过9 / 不通过1（ESC-08 监护材料不足）
- SLA：在途6 / 临期3（ESC-03余6自然日、ESC-08余2工作日、ESC-09当日到期）/ 超时1（ESC-05逾期8自然日）
- 数据域10个：可携带5 / 查阅脱敏不携带3 / 不提供2；ESC-02删除儿童成长档案1,586条
