---
title: 识别直播内容风险 题目卡片
doc_type: other
module: xpert
topic: task-7705056762139234083
status: stable
created: 2026-11-16
updated: 2026-12-17
owner: self
source: ai
---

# 识别直播内容风险 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7705056762139234083 |
| 行业 | 零售电商 |
| 二级Skill | 直播场控运营工作流 |
| 三级Skill | 识别直播内容风险 |
| 对应岗位 | 直播中控、内容总监、内容运营、内容策划、文案策划、短视频策划、摄影师、摄像师、视频剪辑师、创意设计师、直播运营、直播编导 |
| 状态 | 已实测并提交（2026-12-17；平台验证“已完成全部题目”） |
| 能力选择 | 监控直播在线流量 ||| 监控直播商品转化 ||| 配置直播商品链接 ||| 调整直播商品顺序 ||| 识别直播内容风险 ||| 记录直播异常事件 [1/6] |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条 |
| 提示词 | 545 字 |
| 豆包实验 | 真实豆包2.1 Pro高推理已完成（共用时20分27秒；评级基本达标）；旧模拟/污染证据已归档 |

## 产物清单

- `attachments/`（5）：附件01_直播话术记录.xlsx, 附件02_直播内容合规规则.xlsx, 附件03_风险判定口径与边界案例.xlsx, 附件04_处置SOP与输出要求.xlsx, 附件05_商品价格库存与资质证据快照.xlsx
- `deliverables/`（1）：双11第一周直播内容风险识别与处置清单.xlsx
- `simulation/`：空（旧模拟产物已移至 `tmp/work/legacy/legacy_simulation/`）
- `attempt_input/`：prompt.txt（已同步返修后提示词）
- `doubao_output/`：双11第一周直播内容风险识别与处置清单.xlsx（真实实测导出；dimension/公式缓存已修复，内容未改）
- `tmp/`：spec/rubrics/form/fill/upload/stats + `work/legacy/`

## 返修核验

- 本地复算：36条话术中文摘要无判定标签，关键价格/库存/资质证据对象齐
- `tmp/qa_package.py` 当前 0 FAIL / 0 WARN
- 真实实验质量：36条全覆盖，35条等级一致；SC-03高危被降为中危，因此评级基本达标。
- 飞书表格：https://feishu.doubao.com/sheets/JNiMs6dS1hQnWUtCj0ScQQqhned
- 反馈 thread：https://www.doubao.com/thread/xzGQqh0O7lQjeAJ07

## 返修复盘锚点

- 本题最大坑：中文摘要泄漏风险标签；真实实验中 SC-03 高危被降中危，评级必须保持「基本达标」。
- 下次检查：翻译只写事实，不写违规判断；旧表单重填前必须清理旧链接、旧评级、旧附件。
- 总复盘：`docs/retro/2026-12-17-six-rework-retro.md`。

## 平台提交

- 2026-12-17 已重新提交；重开 mark 页验证「已完成全部题目」。
- 提交证据：`tmp/rework_20261216/submit_result_7705056762139234083.json`。
