---
title: 定义产品验收标准 题目卡片
doc_type: other
module: xpert
topic: task-7705056788165414696
status: stable
created: 2026-11-16
updated: 2026-12-17
owner: self
source: ai
---

# 定义产品验收标准 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7705056788165414696 |
| 行业 | 零售电商 |
| 二级Skill | 零售产品需求与发布工作流 |
| 三级Skill | 定义产品验收标准 |
| 对应岗位 | 商品数据分析师、首席数据官、数据分析总监、商务数据分析师、用户数据分析师、供应链数据分析师、数据科学家、推荐算法工程师、搜索算法工程师、定价算法工程师、风控算法工程师、商业智能开发工程师 |
| 状态 | 已实测并提交（2026-12-17；平台验证“已完成全部题目”） |
| 能力选择 | 分析零售业务需求 ||| 编写产品需求说明 ||| 定义产品验收标准 ||| 跟踪产品开发状态 ||| 执行产品验收测试 ||| 提交产品发布审批 [2/6] |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条 |
| 提示词 | 688 字 |
| 豆包实验 | 真实豆包2.1 Pro高推理已完成（共用时15分29秒；评级优秀）；旧模拟/污染证据已归档 |

## 产物清单

- `attachments/`（5）：附件01_新品上市项目计划.xlsx, 附件02_渠道上架规范矩阵.xlsx, 附件03_产品合规要求清单.xlsx, 附件04_验收设计约束与治理要求.xlsx, 附件05_首批质检与备货数据.xlsx
- `deliverables/`（1）：2026春季新品上市验收标准.xlsx
- `simulation/`：空（旧模拟产物已移至 `tmp/work/legacy/legacy_simulation/`）
- `attempt_input/`：prompt.txt（已同步返修后提示词）
- `doubao_output/`：2026春季新品上市验收标准.xlsx（真实实测导出；dimension/公式缓存已修复，内容未改）
- `tmp/`：spec/rubrics/form/fill/upload/stats + `work/legacy/`

## 返修核验

- 本地复算：FM-03/SC-300暂缓、BS-5P/TK-200通过，质检/备货/毛利闭合
- `tmp/qa_package.py` 当前 0 FAIL / 0 WARN
- 真实实验质量：机读事实全对；权重A20/B25与总分线≥90为更严格替代设计，评价中已披露，评级优秀。
- 飞书表格：https://feishu.doubao.com/sheets/EyOps2ngPhv9oGtmTdfcGPNXnoc
- 反馈 thread：https://www.doubao.com/thread/xih8eosZzdvWSEoaZ

## 返修复盘锚点

- 本题最大坑：输入直接给完整验收模型，任务目标与输入循环。
- 下次检查：设计/定义类题目只给目标、约束、原料和反例；GT 写清硬约束与合理替代空间。
- 总复盘：`docs/retro/2026-12-17-six-rework-retro.md`。

## 平台提交

- 2026-12-17 已重新提交；重开 mark 页验证「已完成全部题目」。
- 提交证据：`tmp/rework_20261216/submit_result_7705056788165414696.json`。
