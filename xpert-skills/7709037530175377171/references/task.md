---
title: 月度经营分析结论工作簿
doc_type: task
topic: operating-performance-analysis
status: stable
created: 2026-11-05
updated: 2026-11-05
owner: self
source: ai
---

# 任务 7709037530175377171 生成经营分析结论（P2）

## 题目卡片
| 项 | 值 |
| --- | --- |
| tid | 7709037530175377171 |
| s2 | 经营损益分析工作流 |
| s3 | 生成经营分析结论 |
| industry | 零售电商 |
| meta_hit | false（P2） |
| difficulty | high |
| deliverable | 棉朵BloomBaby_2026-10月度经营分析结论.xlsx |
| attachments | 5 份 xlsx |

## 场景
棉朵BloomBaby（棉朵（上海）母婴科技有限公司）2026-10 月度经营分析。对 5 个渠道、6 个品类、24 个核心 SKU 做
同比（vs 2025-10）/环比（vs 2026-09）/预算达成分析，输出 9 表 Excel 经营分析工作簿：
管理层摘要、渠道/品类/SKU 经营明细、费用率拆解、毛利桥接、库存与现金流、
SKU 预警与行动建议、归集闭合校验。

## 关键数字
- 营业收入 12,690,000.00 元：环比 -2.01%、同比 22.25%、预算达成 98.37%
- 毛利率 37.99%（环比+0.16pp）、费用率 20.96%（环比+0.55pp）
- 净利润 2,160,887.00 元、净利率 17.03%
- 预警 SKU 8 个共 15 项标记；小红书环比-19.99% 异常波动
- 期末库存 10,590,071.35 元环比+8.07%；10月经营净现金流 720,000.00 元、期末余额 29,545,000.00 元

## 产物清单
- attachments/：附件01~05（任务总账/渠道台账/SKU品类明细/费用库存现金流/预算与阈值规范）
- deliverables/棉朵BloomBaby_2026-10月度经营分析结论.xlsx：9 表（管理层摘要置顶，明细表含真实公式+OOXML缓存值）

## meta 说明（P2）
skill_desc/roles/ability_options 留空；ability=「待领题后按平台技能能力选项勾选（spec-pending）」；ability_pick=[]。

## 生成与验证记录
- python3 -B tmp/gen_data.py 生成全部产物+stats.json
- python3 -B tmp/package_template/build_form_assets.py tmp/spec.json 生成表单资产
- python3 -B tmp/qa_package.py answers/7709037530175377171 目标 0 FAIL/2 WARN
