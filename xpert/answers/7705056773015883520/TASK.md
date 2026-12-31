---
title: 提交采购订单审批 题目卡片
doc_type: other
module: xpert
topic: task-7705056773015883520
status: stable
created: 2026-11-16
updated: 2026-12-17
owner: self
source: ai
---

# 提交采购订单审批 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7705056773015883520 |
| 行业 | 零售电商 |
| 二级Skill | 采购订单管理工作流 |
| 三级Skill | 提交采购订单审批 |
| 对应岗位 | 采购总监、采购经理、采购专员、战略采购经理、寻源经理、供应商开发经理、供应商管理专员、供应商绩效经理、供应商质量工程师、采购合同专员、采购成本分析师、采购运营专员 |
| 状态 | 已实测并提交（2026-12-17；平台验证“已完成全部题目”） |
| 能力选择 | 转换采购计划需求 ||| 核验采购订单参数 ||| 创建采购订单草稿 ||| 提交采购订单审批 ||| 跟踪供应商交期 ||| 关闭采购订单 [2/6] |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条 |
| 提示词 | 538 字 |
| 豆包实验 | 真实豆包2.1 Pro高推理已完成（共用时11分10秒；评级优秀）；旧模拟/污染证据已归档 |

## 产物清单

- `attachments/`（5）：附件01_采购订单草稿清单.xlsx, 附件02_供应商框架合同与协议价.xlsx, 附件03_库存与补货测算.xlsx, 附件04_采购订单审批规则.xlsx, 附件05_双11后置备货窗口与业务背景.xlsx
- `deliverables/`（1）：双11后置备货采购订单审批提交包.xlsx
- `simulation/`：空（旧模拟产物已移至 `tmp/work/legacy/legacy_simulation/`）
- `attempt_input/`：prompt.txt（已同步返修后提示词）
- `doubao_output/`：双11后置备货采购订单审批提交包.xlsx（真实实测导出；dimension/公式缓存已修复，内容未改）
- `tmp/`：spec/rubrics/form/fill/upload/stats + `work/legacy/`

## 返修核验

- 本地复算：可提交4/暂缓2/退回6，可提交金额$305,900闭合
- `tmp/qa_package.py` 当前 0 FAIL / 0 WARN
- 真实实验质量：关键结论、计数、金额/排序与GT一致，评级优秀。
- 飞书表格：https://feishu.doubao.com/sheets/NLINszLmYhjCDPtmlVecrb6KnXd
- 反馈 thread：https://www.doubao.com/thread/xl4ECWzmUBhswxAmI

## 返修复盘锚点

- 本题最大坑：附件 05 直接泄漏 PO-D03 交期结论。
- 下次检查：审批题只给窗口、库存、合同、履约事实，不提前写某订单能否满足。
- 总复盘：`docs/retro/2026-12-17-six-rework-retro.md`。

## 平台提交

- 2026-12-17 已重新提交；重开 mark 页验证「已完成全部题目」。
- 提交证据：`tmp/rework_20261216/submit_result_7705056773015883520.json`。
