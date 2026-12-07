---
title: 核验退货物流信息 题目卡片
doc_type: other
module: xpert
topic: task-7709037538740145961
status: draft
created: 2026-12-04
updated: 2026-12-04
owner: self
source: ai
---

# 核验退货物流信息 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037538740145961 |
| 行业 | 零售电商 |
| 二级Skill | 退货逆向履约工作流 |
| 三级Skill | 核验退货物流信息 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby青浦退货仓 逆向物流单证核验（批次RB2026-0415，基准日2026-04-15）：对 240 票退货物流单做退货单号/承运商/轨迹节点/签收信息四要素核验，识别信息缺失/单证不符/丢件/超时/轨迹断点五类异常，判定补录与升级流程，并交叉核验 RMA 授权清单 260 条。任务链路为批次索引→四要素核验→异常分类→升级判定→RMA交叉核验→金额勾稽→闭合校验。

meta 说明：本题为 wave_70 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`；平台能力选项数量/顺序以领取时为准。

## 关键数字（tmp/stats.json 实算）

- 物流单 240 票、RMA 清单 260 条、轨迹节点 1130 条；四要素通过 199、不通过 41。
- 异常 95 票：信息缺失 28、单证不符 13、丢件 18、超时 22、轨迹断点 14；正常 145。
- RMA：已授权 250（有物流 230+应发未发 20）、非授权 10；清单外 4、在册非授权 6。
- 金额：退货货值 76121.00 元、运费 3382.80 元、丢件赔付 504.50 元；勾稽差 0.00。
- 交付物公式：8048 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_逆向物流批次总账.xlsx、附件02_退货物流核验规范.xlsx、附件03_退货物流明细台账.xlsx、附件04_承运商服务与时效台账.xlsx、附件05_RMA退货授权清单.xlsx
- `deliverables/`（1）：棉朵BloomBaby_青浦退货仓逆向物流单证核验方案.xlsx（7 表，真实 Excel 公式+OOXML 缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94 行=70 rubric+24 其他）
- `attempt_input/`：不创建
