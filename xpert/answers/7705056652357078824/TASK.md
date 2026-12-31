---
title: 检索候选供应商 题目卡片
doc_type: other
module: xpert
topic: task-7705056652357078824
status: stable
created: 2026-11-16
updated: 2026-12-17
owner: self
source: ai
---

# 检索候选供应商 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7705056652357078824 |
| 行业 | 零售电商 |
| 二级Skill | 供应商寻源工作流 |
| 三级Skill | 检索候选供应商 |
| 对应岗位 | 采购总监、采购经理、采购专员、战略采购经理、寻源经理、供应商开发经理、供应商管理专员、供应商绩效经理、供应商质量工程师、采购合同专员、采购成本分析师、采购运营专员 |
| 状态 | 已实测并提交（2026-12-17；平台验证“已完成全部题目”） |
| 能力选择 | 定义供应商寻源条件 ||| 检索候选供应商 ||| 核验供应商经营资质 ||| 比较供应商报价条件 ||| 评估供应商供货能力 ||| 确定供应商候选名单 [5/6] |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条 |
| 提示词 | 554 字 |
| 豆包实验 | 真实豆包2.1 Pro高推理已完成（共用时12分50秒；评级优秀）；旧模拟/污染证据已归档 |

## 产物清单

- `attachments/`（5）：附件01_寻源需求书.xlsx, 附件02_供应商池主数据.xlsx, 附件03_候选筛选规则与评分口径.xlsx, 附件04_供应商资质与风险台账.xlsx, 附件05_寻源决策约束与对标背景.xlsx
- `deliverables/`（1）：NB纸尿裤日用型候选供应商检索报告.xlsx
- `simulation/`：空（旧模拟产物已移至 `tmp/work/legacy/legacy_simulation/`）
- `attempt_input/`：prompt.txt（已同步返修后提示词）
- `doubao_output/`：NB纸尿裤日用型候选供应商检索报告.xlsx（真实实测导出；dimension/公式缓存已修复，内容未改）
- `tmp/`：spec/rubrics/form/fill/upload/stats + `work/legacy/`

## 返修核验

- 本地复算：合格8家、淘汰28家、G1~G8聚合10/2/2/3/4/3/3/4闭合
- `tmp/qa_package.py` 当前 0 FAIL / 1 WARN（已提交历史输入公式文本遗留）
- 真实实验质量：关键结论、计数、金额/排序与GT一致，评级优秀。
- 飞书表格：https://feishu.doubao.com/sheets/SvbostUsmhN74ZtKxeUchSBBnyb
- 反馈 thread：https://www.doubao.com/thread/xeapg96bB39eDbckN

## 返修复盘锚点

- 本题最大坑：供应商备注泄漏淘汰结论，且门槛统计口径存在两套解释。
- 下次检查：输入只给原始事实，不写淘汰原因；先定义门槛链分母，再写 GT/rubric。
- 技术警示：`附件01_寻源需求书.xlsx` 的 `寻源需求!C10` 是误存为公式的说明文字；新题上传前必须检查公式合法性和缓存。
- 总复盘：`docs/retro/2026-12-17-six-rework-retro.md`。

## 平台提交

- 2026-12-17 已重新提交；重开 mark 页验证「已完成全部题目」。
- 提交证据：`tmp/rework_20261216/submit_result_7705056652357078824.json`。
