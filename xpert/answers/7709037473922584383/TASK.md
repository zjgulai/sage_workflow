---
title: 发布商业内容 题目卡片
doc_type: other
module: xpert
topic: task-7709037473922584383
status: draft
created: 2026-12-02
updated: 2026-12-02
owner: self
source: ai
---

# 发布商业内容 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037473922584383 |
| 行业 | 零售电商 |
| 二级Skill | 商业内容审编发布工作流 |
| 三级Skill | 发布商业内容 |
| 对应岗位 | 内容审核专员、商业内容编辑、社媒运营、达人运营、合规专员、Listing运营 |
| 状态 | 待领取 |
| 能力选择 | 平台规则适用核查 、 违规等级判定 、 渠道特定规则适配 、 审核报告输出 [4/5] |
| 难度 | 中（medium） |
| 联网/时限 | 否/否 |
| Rubric | 10 条（rubrics10 为加分项） |
| 豆包实验 | 未实测（待领取后按 SUBMISSION_SOP 回填） |

## 场景一句话

棉朵BloomBaby双12大促（发布窗口2025-12-05~12-12）排期锁定前，对20条待发布商业内容（6平台矩阵：抖音/小红书/TikTok Shop/快手/视频号/Amazon Posts）执行档期冲突、频控与授权有效性核验，输出排期执行单。

## 产物清单

- `attachments/`（5）：附件01_双12商业内容发布任务单.xlsx, 附件02_发布排期规则SCH-STD-02.xlsx, 附件03_平台排期占用与频次台账.xlsx, 附件04_达人授权与报备台账.xlsx, 附件05_双12档期资源位与主题窗口.xlsx
- `deliverables/`（1）：双12商业内容发布排期执行单.xlsx（5表：发布执行明细/规则命中明细/处置统计/平台×处置交叉/口径说明）
- `tmp/`：spec.json / gen_data.py / stats.json / rubrics_fill.json / form_extra.json / fill_task.js / upload_files.js

## 关键数字

- 处置分布：按期发布6 / 延期6 / 补件后发布4 / 转人工2 / 取消2（分母20）
- 延期新档期：T-09→12-05、T-10→12-09、T-11→12-19（WX周上限，错过窗口）、T-12→12-17（AMZ周上限）、T-13→12-09（SKU滚动频控）、T-14→12-17（达人周频）
- 规则命中：SCH-01×1 / SCH-02×2 / SCH-03×2 / SCH-04×1 / SCH-05×1 / SCH-06×2 / SCH-07×1 / SCH-08×1 / SCH-09×2 / SCH-10×2
- 证据：tmp/stats.json（gen_data.py 引擎可复算）
