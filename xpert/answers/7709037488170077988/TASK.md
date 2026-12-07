---
title: 编制零售数据目录（指标口径字典专项） 题目卡片
doc_type: other
module: xpert
topic: task-7709037488170077988
status: draft
created: 2026-12-02
updated: 2026-12-02
owner: self
source: ai
---

# 编制零售数据目录 · 指标口径字典专项 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037488170077988 |
| 行业 | 零售电商 |
| 二级Skill | 零售数据治理工作流 |
| 三级Skill | 编制零售数据目录 |
| 对应岗位 | 待领题后回填（spec-pending） |
| 状态 | 待领取（答案包已生成，spec-pending） |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（rubrics10 为加分项） |
| 豆包实验 | 未实测（待领取后按 SUBMISSION_SOP 流程） |

## 产物清单

- `attachments/`（5）：附件01_业务指标口径申报台账.xlsx, 附件02_指标语义治理规则与版本规范.xlsx, 附件03_派生指标血缘映射申报表.xlsx, 附件04_口径冲突登记与证据表.xlsx, 附件05_指标语义资产盘点与版本记录.xlsx
- `deliverables/`（1）：指标口径字典与派生血缘治理台账.xlsx（6 sheet：指标字典总览/指标口径字典/派生血缘映射/口径冲突判定/版本治理台账/口径说明与判例；总览含 COUNTA/COUNTIF/除法真实公式与 OOXML 缓存值）
- `tmp/`：spec.json / gen_data.py / stats.json / rubrics_fill.json / form_extra.json / fill_task.js / upload_files.js

## 场景与关键数字（stats.json 可复算）

- 场景：棉朵BloomBaby FY2026 年终经营复盘与 FY2027 预算编制前，统一指标语义层目录；基准日 2026-11-20。
- 范围边界（R-01）：只编制指标语义层目录；不编制物理数据资产、表级目录、字段 owner、密级、存储位置。
- 正式目录：26 个指标=原子 12 个（AT001~AT012）+派生 14 个（D001~D014）；已发布 25 个、评审中 1 个（D014 存货周转天数 v0.9）。
- 核心口径：GMV=有效零售订单支付金额合计；营业收入=GMV-退款金额；毛利率=毛利额/营业收入；复购率=滚动 365 天复购买家数/支付买家数；退货率=退货商品金额/GMV。
- 派生血缘：申报 35 条直接输入边；采纳 27 条、拒绝 8 条；14/14 个派生指标输入闭合，血缘覆盖率 100.0%，采纳率 77.1%。
- 冲突裁决：12 个判例=同名异义 7 个+异名同义 5 个；高严重度 5 个、中严重度 4 个、低严重度 3 个。
- 语义资产：34 个语义资产=26 个正式候选+8 个别名/冲突资产；待废弃/待合并且仍有下游引用资产 4 个（下单GMV×11、毛GMV收入×7、人均客单价×3、净GMV×8）；限制使用专题资产 4 个。
- 版本治理：41 条版本记录；合规 38 条、违规 3 条，合规率 92.7%；违规为 VER-037 毛利率 v1.1 major-as-minor、VER-039 退货率 v1.1 major-as-minor、VER-041 转化率 v1.0 静默覆盖/审批缺失。

## 备注

- P2 题：meta_hit=false；skill_desc / roles / ability_options 留空，ability 为占位串，ability_pick=[]，领题后回填。
- 与 T5 实质区隔：T5 是全司物理数据资产大盘点（数据域×系统×owner×密级表级目录）；本题是指标语义层目录（原子/派生指标定义、派生血缘映射、口径冲突裁决、版本治理），对象、证据、输出和判例类型均不同。
- 本题不创建 `attempt_input/`；未做豆包实测。

## 质量门禁

- 已跑：`python3 -B tmp/qa_package.py answers/7709037488170077988` → `--- 1 packages: 0 FAIL, 2 WARN ---`
- WARN 均为 P2 预期项：`spec-pending: skill描述/对应岗位为空(领题后回填)`；`meta_hit=false 且无 ability 预置(预期,领题补)`。
