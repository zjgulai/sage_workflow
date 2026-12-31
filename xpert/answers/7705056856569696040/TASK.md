---
title: 发布客服知识版本 题目卡片
doc_type: other
module: xpert
topic: task-7705056856569696040
status: stable
created: 2026-11-16
updated: 2026-12-17
owner: self
source: ai
---

# 发布客服知识版本 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7705056856569696040 |
| 行业 | 零售电商 |
| 二级Skill | 客服知识与话术工作流 |
| 三级Skill | 发布客服知识版本 |
| 对应岗位 | 客服经理、客服主管、在线客服专员、电话客服专员、售后客服专员、客服质检专员、客服培训师、客服知识库运营、客户体验总监、工单运营专员、客诉处理专员、客户之声经理 |
| 状态 | 已实测并提交（2026-12-17；平台验证“已完成全部题目”） |
| 能力选择 | 收集客户高频问题 ||| 提炼客户问题意图 ||| 编写客服知识条目 ||| 核验客服政策口径 ||| 发布客服知识版本 ||| 评估客服知识命中率 [2/6] |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条 |
| 提示词 | 620 字 |
| 豆包实验 | 真实豆包2.1 Pro高推理已完成（共用时15分30秒；评级优秀）；旧模拟/污染证据已归档 |

## 产物清单

- `attachments/`（5）：附件01_事故通报_INC-2025-11-08.xlsx, 附件02_紧急热修发布规则.xlsx, 附件03_热修候选条目清单.xlsx, 附件04_渠道机器人与生效范围.xlsx, 附件05_冻结窗口与例外审批.xlsx
- `deliverables/`（1）：客服知识KB-v2025.11.09.1-hotfix.1发布执行单.xlsx
- `simulation/`：空（旧模拟产物已移至 `tmp/work/legacy/legacy_simulation/`）
- `attempt_input/`：prompt.txt（已同步返修后提示词）
- `doubao_output/`：客服知识KB-v2025.11.09.1-hotfix.1发布执行单.xlsx（真实实测导出；dimension/公式缓存已修复，内容未改）
- `tmp/`：spec/rubrics/form/fill/upload/stats + `work/legacy/`

## 返修核验

- 本地复算：热修发布7条、排除3条、常规延期8条闭合
- `tmp/qa_package.py` 当前 0 FAIL / 0 WARN
- 真实实验质量：关键结论、计数、金额/排序与GT一致，评级优秀。
- 飞书表格：https://feishu.doubao.com/sheets/BTjds6vzKhGm7vtf6yccXOmgnxd
- 反馈 thread：https://www.doubao.com/thread/x3OPm7KRF2h0o0Z20

## 返修复盘锚点

- 本题最大坑：结果文件混入提示词附件，实验输入被污染。
- 下次检查：上传前做三类附件文件名交集检查；分享链接和反馈链接不得同源冒充。
- 总复盘：`docs/retro/2026-12-17-six-rework-retro.md`。

## 平台提交

- 2026-12-17 已重新提交；重开 mark 页验证「已完成全部题目」。
- 提交证据：`tmp/rework_20261216/submit_result_7705056856569696040.json`。
