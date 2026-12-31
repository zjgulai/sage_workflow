# sage-asset

Xpert 零售电商标注任务答案资产库与评测基准源（1,179 道高复杂度零售电商工作流任务答案包、题目档案、批次波次台账与质量门禁 SOP，同时作为 `zjgulai/sage_workflow` 上游考卷与领域证据供给源）。

## 目录地图

| 目录 | 内容 |
|---|---|
| `source/` | 三个源 Excel 工作簿：通过案例标准（`xpert-task-7681609119376494388-review-results.xlsx`）、题目表（`768…`）、主题目表（`770…`，5.4 MB） |
| `answers/` | **核心资产**。1,179 个 `answers/<tid>/` 任务答案包（固定含 `TASK.md`、`answer.json` 94 字段答案、`attachments/` 输入附件、`deliverables/` GT 交付物、`doubao_output/` 实测输出、`simulation/` 模拟盲答、`attempt_input/`、`tmp/`）+ `answers/_shared/` 5 份核心契约文档（`BRAND_BIBLE.md` / `TASK_QUALITY_GATE.md` / `DOUBAO_IO.md` / `SIMULATION_PLAN.md` / `SUBMISSION_SOP.md`）及共享数据 `data/` |
| `docs/tasks/` | 1,179 题档案 `docs/tasks/<tid>.md` + [docs/tasks/README.md](docs/tasks/README.md) 总索引（与 `answers/<tid>/` 保持 1:1:1 全闭环） |
| `docs/retro/` | 3 份里程碑复盘（`2026-11-28-24h-retro.md`、`2026-12-04-wave-runner-retro.md`、`2026-12-17-six-rework-retro.md`） |
| `docs/plans/` | 生产规划与分波次执行方案（`2026-11-28-batch-answer-pack-plan.md`、`2027-01-01-repo-cleanup-and-wave-execution-plan.md`） |
| `batches/` | 批次与波次台账共 196 个文件，含 `wave_plan.json`（775 题 `wave_00~wave_98` 全 `ready`）、`batch_registry.json` 及各前缀批次 JSON |
| `scripts/` | 可复用工具脚本与评审基线（`build_workbook.py`、`local_static_server.py`、`verdicts.json`） |
| `tmp/` | 核心构建与门禁工具链（`package_template/`、`qa_package.py`、`xlsx_common.py`、`xlsxutil.py`、`wave_closeout_check.py`、`wave_status_tool.py`、`wave_runner_sop.md`）及阶段作业留档（返修取证、待领取盘点与按批 `doubao_prompt_pack_*`） |

## 状态看板（截至 2027-01-01）

- **全仓答案包总量**：**1,179 题**（`7705*` 初批 402 题 + `7709037*` 波次批 777 题；覆盖 96 个二级工作流、505 个三级原子 Skill）
- **平台已提交（验证「已完成全部题目」）**：**12 题**（早期真实实测 5 题 + 2026-12-17 六题结构性返修真实实测重提 6 题 + API 历史提交 1 题 `7705056562822024979`）
- **平台待领取可作业池（`statusType=2`，2026-12-17 盘点快照）**：**178 题**（仓库预制覆盖率 **178/178 = 100%**；现行 `tmp/qa_package.py` 强化门禁直通 **96 题**，提交前待技术/后缀/结构整备 **82 题**；受平台同时最多持有 3 题约束分波次实测提交）
- **离线历史沉淀池（平台已被他人领取或归档）**：**989 题**（留存作为 `sage_workflow` 离线知识证据与 L2 评测语料）

## 作业流程与质量门禁

每道题须严格按「前置门禁 → 独立豆包实测 → 表单回填提交 → 重开验真」闭环执行，禁止跳过自动化检查或混用模拟产物：

| 文档 | 职责 |
|---|---|
| [answers/_shared/TASK_QUALITY_GATE.md](answers/_shared/TASK_QUALITY_GATE.md) | 前置结构、输入防泄漏防火墙（G0~G3）与自动校验入口（`python3 -B tmp/qa_package.py answers/<tid>`） |
| [answers/_shared/DOUBAO_IO.md](answers/_shared/DOUBAO_IO.md) | 豆包 2.1 Pro 高推理真实实测输入/输出契约、单题独立会话纪律与 `simulation/` 严格隔离 |
| [answers/_shared/SUBMISSION_SOP.md](answers/_shared/SUBMISSION_SOP.md) | Xpert mark-v3 Garfish shadow DOM 表单填报、`localhost:18923` 附件静态服务、暂存验证→提交→重开验证「已完成全部题目」全链路 |
| [docs/retro/2026-12-17-six-rework-retro.md](docs/retro/2026-12-17-six-rework-retro.md) | 2026-12-17 六题批量打回结构性返修复盘与强化门禁依据 |
| [docs/plans/2027-01-01-repo-cleanup-and-wave-execution-plan.md](docs/plans/2027-01-01-repo-cleanup-and-wave-execution-plan.md) | 仓库清理闭环、178 题分波次实测提交排期与 `zjgulai/sage_workflow` 联动同步总方案 |
