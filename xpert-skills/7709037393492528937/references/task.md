---
title: 订单状态核验工作底稿
doc_type: task
topic: order-status-verification
status: stable
created: 2026-03-05
updated: 2026-03-05
owner: self
source: ai
---

# 任务 7709037393492528937 核验商品订单状态（P2）

## 题目卡片
| 项 | 值 |
| --- | --- |
| tid | 7709037393492528937 |
| s2 | 退换货与退款工作流 |
| s3 | 核验商品订单状态 |
| industry | 零售电商 |
| meta_hit | false（P2） |
| difficulty | high |
| deliverable | 棉朵BloomBaby_订单状态核验工作底稿.xlsx |
| attachments | 5 份 xlsx |

## 场景
棉朵BloomBaby（棉朵（上海）母婴科技有限公司）订单状态核验批次 OB2026-0305，核验基准日 2026-03-05，下单窗口 2026-01-05~2026-03-05（60天）。对 120 笔订单做六态状态机+证据一致性+金额勾稽+时间逻辑+超时未关五维核验，输出 7 表 Excel 核验底稿。

与同波 T4（7709037467601473316 售后关联订单状态回溯）区隔：本题只做基础订单生命周期状态核验，不回溯售后单对订单状态的影响。

## 关键数字
- 订单总数 120，渠道 6，状态 6
- 状态分布：待付款6/待发货14/已发货18/已签收22/已完成50/已取消10
- 异常 16 笔（异常率 13.333333%）：证据缺失4、字段冲突2、非法流转2、金额不勾稽3、时间倒置2、超时未关3
- 一致 104 笔；金额勾稽差合计(已支付) 0.99 元
- 渠道分布：TM26/JD22/DY20/PDD18/APP18/VX16

## 产物清单
- attachments/：附件01~05（任务总账/状态机规则/订单明细台账/渠道运营与物流/判定阈值）
- deliverables/棉朵BloomBaby_订单状态核验工作底稿.xlsx：7 表（结论总览/明细32列含真实公式/渠道状态矩阵/生命周期分析/异常处置/勾稽闭合/报告）

## meta 说明（P2）
skill_desc/roles/ability_options 留空；ability=「待领题后按平台技能能力选项勾选（spec-pending）」；ability_pick=[]。

## 生成与验证记录
- python3 -B tmp/gen_data.py 生成全部产物+stats.json
- python3 -B tmp/package_template/build_form_assets.py tmp/spec.json 生成表单资产
- python3 -B tmp/qa_package.py answers/7709037393492528937 目标 0 FAIL/2 WARN
