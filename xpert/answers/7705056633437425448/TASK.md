---
title: 编辑内容脚本结构 题目卡片
doc_type: other
module: xpert
topic: task-7705056633437425448
status: stable
created: 2026-11-16
updated: 2026-12-17
owner: self
source: ai
---

# 编辑内容脚本结构 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7705056633437425448 |
| 行业 | 零售电商 |
| 二级Skill | 商业内容审编发布工作流 |
| 三级Skill | 编辑内容脚本结构 |
| 对应岗位 | 内容总监、内容运营、内容策划、文案策划、短视频策划、摄影师、摄像师、视频剪辑师、创意设计师、直播运营、直播编导、直播主播 |
| 状态 | 已实测并提交（2026-12-17；平台验证“已完成全部题目”） |
| 能力选择 | 核验内容商业信息 ||| 编辑内容脚本结构 ||| 检查内容平台规则 ||| 核验内容广告标识 ||| 提交内容发布审核 ||| 发布商业内容 [4/6] |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条 |
| 提示词 | 680 字 |
| 豆包实验 | 真实豆包2.1 Pro高推理已完成（共用时27分13秒；评级优秀）；旧模拟/污染证据已归档 |

## 产物清单

- `attachments/`（5）：附件01_短视频脚本库.xlsx, 附件02_脚本结构规范CS-STD-01.xlsx, 附件03_商品卖点卡.xlsx, 附件04_双11短视频排期与目标.xlsx, 附件05_返修资源与投放优先级约束.xlsx
- `deliverables/`（1）：脚本结构审校报告.xlsx
- `simulation/`：空（旧模拟产物已移至 `tmp/work/legacy/legacy_simulation/`）
- `attempt_input/`：prompt.txt（已同步返修后提示词）
- `doubao_output/`：脚本结构审校报告.xlsx（真实实测导出；dimension/公式缓存已修复，内容未改）
- `tmp/`：spec/rubrics/form/fill/upload/stats + `work/legacy/`

## 返修核验

- 本地复算：处置5/16/3、缺陷31个、返修优先级P0/P1/P2/P3=3/10/5/6闭合
- `tmp/qa_package.py` 当前 0 FAIL / 0 WARN
- 真实实验质量：关键结论、计数、金额/排序与GT一致，评级优秀。
- 飞书表格：https://feishu.doubao.com/sheets/TV1vsOLBbhVhfCt1IR0c0Uqynw0
- 反馈 thread：https://www.doubao.com/thread/x38YHhRgkPhcHvQPq

## 返修复盘锚点

- 本题最大坑：模拟代答进入豆包区且资质串题，证据链直接失效。
- 下次检查：任何「模拟/代答/非真实豆包」不得进入 answer.json 豆包区；模板复制后先核对题目身份六项。
- 总复盘：`docs/retro/2026-12-17-six-rework-retro.md`。

## 平台提交

- 2026-12-17 已重新提交；重开 mark 页验证「已完成全部题目」。
- 提交证据：`tmp/rework_20261216/submit_result_7705056633437425448.json`。
