# sage-asset
零售工作流

Xpert 标注任务答案资产库：402 道零售电商「作业」题的完整答案包、题目档案、批次波次数据与作业流程 SOP。

## 目录地图

| 目录 | 内容 |
|---|---|
| `source/` | 三个源 Excel 工作簿：通过案例标准、题目表（768…）、主题目表（770…，5.4MB） |
| `answers/` | **核心资产**。`answers/<tid>/` 每题一包：`TASK.md`（数据卡片）、`answer.json`（94 字段答案）、`attachments/`（输入附件）、`deliverables/`（GT 交付物）、`doubao_output/`（豆包实测输出）、`simulation/`（模拟盲答）、`attempt_input/`、`tmp/`；`answers/_shared/` 为跨题共享文档（品牌圣经 / 模拟计划 / 提交 SOP / 共享数据） |
| `docs/tasks/` | 每题档案 `docs/tasks/<tid>.md` + `README.md` 总索引（402 行状态表） |
| `batches/` | 批次波次 JSON（wave/flip/repair/resim/rf/sim 前缀区分），含 `batch_registry.json` |
| `scripts/` | 可复用脚本（`build_workbook.py` + `verdicts.json`） |
| `tmp/` | 一次性脚本、中间产物、分析输出（历史留档） |

## 状态看板（截至 2026-11-20）

- 已提交（平台验证「已完成全部题目」）：7 题
- 作答中（表单已填+暂存，待豆包实测）：1 题 `7705057155489713947`（制定整合传播方案）
- 待领取：~66 题（平台限制同时最多持有 3 题未提交）

## 作业流程

提交 SOP 见 `answers/_shared/SUBMISSION_SOP.md`（Garfish shadow DOM 表单、localhost:18923 附件服务、暂存→验证→提交→重开验证 全链路）。
