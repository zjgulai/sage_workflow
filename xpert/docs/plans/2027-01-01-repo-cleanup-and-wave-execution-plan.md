---
title: 仓库整理、双仓联动与待完成任务分波次执行方案
doc_type: plan
module: xpert
topic: repo-cleanup-and-wave-plan
status: active
created: 2027-01-01
updated: 2027-01-01
owner: self
source: human+ai
---

# 仓库整理、双仓联动与待完成任务分波次执行方案

## 0. 结论

`zjgulai/sage-asset` 已完成全部 **1,179 题** 预制答案包资产沉淀（`wave_00~wave_98` 共 **775 题** 全部 `ready`，覆盖平台待领取池 **178/178 题**），核心瓶颈已从「批量产包」切换为三项收口工作：

1. **仓库止血与分层治理（Stage R0 ~ R3）**：立刻恢复工作区误删的 **11 项** 核心生产工具链，正式 `git rm --cached` 退库 **1,872 项** 历史归档与过期 prompt 包，补齐 `docs/tasks/7709037530175557395.md` 恢复 `1,179` 账实 `1:1:1` 闭合，并将本地领先 `origin/main`（`52f72f25`）的 2 个返修/补丁提交及本次整理一并推送对齐。
2. **平台待领取池 178 题分波次实测收割（Wave W0 ~ W3, W5 ~ W6）**：全量 `python3 -B tmp/qa_package.py` 实测 **96 题 `rc=0` 直通 + 82 题 `rc=1` 待修**。先经 **Wave W0**（0.5 天离线清障）将 `7709037*` 系列 **170 题** 离线技术缺陷清零，再受平台 **同时最多持有 3 道作答中题目** 约束，采用 **3 题微批次（Micro-batch）流水线** 推进 `W1（9 题标杆首航）→ W2（103 题主力 P0/P1）→ W3（58 题 P2 元数据现场回填）→ W5（8 题旧 7705* 兜底按需重做）→ W6（收官封板）`。
3. **跨仓快照同步与门禁回流（Wave W4）**：对齐 `zjgulai/sage_workflow`（Public，`main` @ `36c3cbd8`）与 `zjgulai/sage-asset`（Private）的快照代差（当前停留在 `52f72f25` / 1,170 题），在严格执行公仓脱敏与零答案泄漏红线的前提下，将 6 题无泄漏返修正本、`wave_98` 9 题、最新复盘与 G1~G3 质量门禁回流至 `xpert-skills`、`xpert_exam_packs.json` 及 `under_review_skill/xpert-wave-runner/`。

---

## 1. 盘点总览与未提交/未推送状态台账

### 1.1 Git 分支基线与未推送提交安全审计

截至本方案立项，`zjgulai/sage-asset` 本地 `main` 领先远端 `origin/main` 2 个提交，未推送变更已通过安全审计：

| 项目 | 基线 / 提交 | 日期 | 变更规模与内容摘要 | 安全与合规状态 |
|---|---|---|---|---|
| 远端基线 `origin/main` | `52f72f25` | 2026-12-05 | 历史远端同步点（同时也是 `zjgulai/sage_workflow` 当前快照锚点） | 已推送 |
| 本地未推送 #1 | `ae4d458a` | 2026-12-17 | 六题结构性返修提交态归档 + 复盘门禁强化（1,256 文件变更） | 已审计通过（零泄漏） |
| 本地未推送 #2 | `b48d4878` | 2026-12-17 | `wave_98` 9 题补丁批 closeout，补齐 178/178 待领取池覆盖 | 已审计通过（零泄漏） |

- **未推送 `tmp/` 安全审计结论**：对上述提交新增/修改的 `tmp/` 下 **1,105 个文件** 完成凭证扫描，确认**零会话 Cookie、零 Bearer Token 泄漏**；`indexeddb_profile*_copy` 与 `leveldb_dump` 仅为浏览器 `localforage` 表单草稿记录（非鉴权凭据，拟于 Stage R2 质检通过后移除）。

### 1.2 未提交工作区状态与 1,883 项删除二分法裁决

工作区共检测出 **1,883 项 ` D`（工作区删除、未暂存）**，0 项修改，0 项未跟踪文件；另含 **1,186 项已忽略文件**（`.DS_Store`、`__pycache__/`、`tmp/rework_20261216/venv-formulas/` 4,425 文件）与 **1 个空目录 `copies/`**。经活跃引用扫描，对全部 1,883 项 ` D` 作出二分法裁决：

| 裁决类别 | 路径 / 对象 | 文件数 | 体积 / 活跃引用证据 | 历史留档与处置动作 |
|---|---|---|---|---|
| 误删必恢复（11 项） | `tmp/package_template/` | 6 | 876 处活跃引用（全仓答案包核心生成模板） | 从 `HEAD` 无损恢复落盘 |
| 误删必恢复（11 项） | `tmp/xlsx_common.py` | 1 | 799 处活跃导入（`answers/<tid>/tmp/gen_data.py` 共享库） | 从 `HEAD` 无损恢复落盘 |
| 误删必恢复（11 项） | `tmp/xlsxutil.py` | 1 | 13 处活跃导入（xlsx 辅助校验工具） | 从 `HEAD` 无损恢复落盘 |
| 误删必恢复（11 项） | `tmp/wave_closeout_check.py` | 1 | 波次 closeout 必跑校验脚本 | 从 `HEAD` 无损恢复落盘 |
| 误删必恢复（11 项） | `tmp/wave_status_tool.py` | 1 | `batches/wave_plan.json` 状态机流转工具 | 从 `HEAD` 无损恢复落盘 |
| 误删必恢复（11 项） | `tmp/wave_runner_sop.md` | 1 | 波次作业标准操作规程（下游 `xpert-wave-runner` 源文档） | 从 `HEAD` 无损恢复落盘 |
| 确认退库（1,872 项） | `tmp/archive/` | 1,103 | 约 42.2 MB 历史阶段归档，无活跃脚本依赖 | 已在 `882a5c6a` 历史留档；执行 `git rm --cached` 正式退库 |
| 确认退库（1,872 项） | `tmp/doubao_run_pack/` | 769 | 1.90 MB，2026-12-04 旧版 766 题 prompt 包，早于 12-17 泄漏防火墙门禁且已被按批 `tmp/doubao_prompt_pack_<日期><序号>/` 规范取代 | 已在 `69152347` 历史留档；执行 `git rm --cached` 正式退库 |

> **收益**：恢复 11 项核心工具链保障全仓脚本可复跑；退库 1,872 项过期归档包可彻底消除 `git status` 235 KB 阻塞。

### 1.3 账实不一致与卫生缺陷修复清单

1. **档案 1:1:1 闭合修复**：补齐缺失档案 `docs/tasks/7709037530175557395.md`，实现 `answers/`（1,179）↔ `docs/tasks/<tid>.md`（1,179）↔ `docs/tasks/README.md`（1,179）三账 `1:1:1` 完全一致。
2. **计划与入口文档状态刷新**：更新根 `README.md` 全局统计与目录说明；将 [docs/plans/2026-11-28-batch-answer-pack-plan.md](./2026-11-28-batch-answer-pack-plan.md) 标记为 `completed` 并指向本方案。
3. **忽略规则与空目录清理**：在 `.gitignore` 中增补 `venv*/`、`.venv/`、`copies/`，并删除空目录 `copies/`。

---

## 2. 全仓 1,179 题资产与待完成任务全景盘点

### 2.1 全仓资产版图与三大池分布

全仓 **1,179 题** 由 `7705*` 初批 **402 题** 与 `7709037*` 波次批 **777 题**（其中 `wave_00~wave_98` 共 **775 题** 入 `batches/wave_plan.json` 且全 `ready`，另含早期独立提交题）构成，覆盖 **96 个二级工作流（`s2`）**、**505 个三级原子任务（`s3`）**。

| 资产池 | 题数 | 占比 | 覆盖范围与现状 | 业务处置策略 |
|---|---:|---:|---|---|
| 已提交池 | 12 | 1.0% | 5 题 `7709037*` 实测 + 6 题 12-17 返修重提 + 1 题早期 API 模拟提交 | 跟进质检结果；观察名单若打回按结构性返修 SOP 重做 |
| 平台待领取池（核心主线） | 178 | 15.1% | 74 个二级工作流，100% 已有预制包，0 题豆包实测提交（96 题 `rc=0` + 82 题 `rc=1`） | 按 **Wave W0 ~ W3, W5** 离线清障并分批完成真实豆包 2.1 Pro 实测与提交 |
| 离线沉淀池 | 989 | 83.9% | 平台侧已非待领取态（含 386 题旧 `7705*` 模拟字段包） | **冻结线上提交动作**（旧 `7705*` 严禁直提平台），转为 `zjgulai/sage_workflow` 离线知识与评测资产 |
| 合计 | 1,179 | 100.0% | 96 个二级工作流 / 505 个三级原子任务 | 三账 `1:1:1` 闭合管理 |

### 2.2 已提交池明细（12 题）

| 分组 | 题数 | 题目 ID 清单 | 当前状态与跟进要求 |
|---|---:|---|---|
| `7709037*` 真实实测提交 | 5 | `7709037410340310803`, `7709037430448672553`, `7709037430448820009`, `7709037434089115434`, `7709037526645149459` | 已完成真实豆包 2.1 Pro 实测与平台提交，作为标杆样本留存 |
| 12-17 六题返修重提 | 6 | `7705056633437425448`, `7705056652357078824`, `7705056762139234083`, `7705056773015883520`, `7705056788165414696`, `7705056856569696040` | 2026-12-17 重开 mark 页均验「已完成全部题目」，**待跟进平台质检结果**；`7705056652357078824`（`8824`）含 1 项历史输入公式文本 `WARN` 备查 |
| 早期 API 模拟提交观察项 | 1 | `7705056562822024979` | 列入**质检打回观察名单**；一旦触发平台打回，在 Wave W5 严格按 12-17 结构性返修 SOP 重做 |

### 2.3 核心待完成业务主线：平台待领取池 178 题 QA 分级台账

对平台待领取池 **178 题** 全量运行 `python3 -B tmp/qa_package.py` 实测，结果按门禁状态精确分为 **5 档（6 细分列：96 题 `rc=0` 直通 + 82 题 `rc=1` 待修）**：

| 档位 | `qa_package.py` 退出码 | 题数 | 来源与优先级 | 根因诊断 | 目标执行波次 |
|---|---|---:|---|---|---|
| Tier A | `rc=0`（门禁全绿） | 96 | `wave_98` 标杆 9 题 + `wave_00` P0 1 题 + `wave_01~96` P1 86 题 | 门禁全绿；`wave_01~96` 86 题进豆包前须做 G1 输入无泄漏快速目检 | Wave W1（9 题）+ Wave W2（87 题） |
| Tier B | `rc=1`（仅占位未闭合） | 47 | `wave_01~96` P2 | xlsx 与公式缓存全绿；仅 `answer.json` 能力字段为旧占位符 `待领题后按平台技能能力选项勾选（spec-pending）` 缺 `[n/m]` 后缀 | Wave W0.3 规范脚本 + Wave W3 领题现场回填 |
| Tier C0 | `rc=1`（输入硬性污染） | 1 | P1 | `附件05_任务单与验收标准.xlsx` XML 含 `deliverables/` 字样，触发 G1 泄漏阻断 | Wave W0.1 离线脱敏重生成 → Wave W2 提交 |
| Tier C1 | `rc=1`（计数失配 + 缺缓存） | 1 | P1 | `answer=[5/5]` 但 `picks=4, options=4`，且交付物缺 55/2017 公式缓存 | Wave W0.1 离线对齐与补缓存 → Wave W2 提交 |
| Tier C2 | `rc=1`（xlsx 公式技术缺陷） | 25 | 14 P1 + 11 P2 | `.xlsx` 公式缓存缺失，或以 `=` 开头但误用 `×/÷` Unicode 运算符的伪公式 | Wave W0.2 离线批修 → P1 入 W2 / P2 入 W3 |
| Tier D | `rc=1`（旧架构模拟污染） | 8 | `7705*` 旧批 | 含 SWE-2 模拟代答污染、缺 `tmp/` 表单脚本、其中 3 题仅 4 附件 | Wave W5 末波按需结构性重做（严禁直提） |
| 合计 | 96 `rc=0` / 82 `rc=1` | 178 | 74 个二级工作流 | 170 题 `7709037*` 经 W0 后技术缺陷清零；8 题 `7705*` 隔离兜底 | W0 → W1 → W2 → W3 → W5 → W6 |

#### 各档位逐题 ID 清单

- **Tier A — `wave_98` 后复盘标杆批（9 题，`rc=0`）**：
  - P1（5 题）：`7709037531724222262`, `7709037418725035817`, `7709037421656510271`, `7709037310394437430`, `7709037424760606518`
  - P2（4 题）：`7709037498102468388`, `7709037436701478710`, `7709037405281914678`, `7709037385124335402`
- **Tier A — `wave_00` P0（1 题，`rc=0`）**：
  - `7709037534776971049`
- **Tier A — `wave_01~96` P1（86 题，`rc=0`）**：
  - 分布于 `batches/wave_plan.json` 对应波次，领题实测前仅需过 G1 输入无泄漏快速目检。
- **Tier B — `wave_01~96` P2 能力占位待回填（47 题，`rc=1`）**：
  - 全部 xlsx 与公式缓存已通过门禁，仅缺平台真实能力选项 `[n/m]` 后缀；领题时从 mark 页提取真实 `skill_desc/roles/ability_options` 重跑 `build_form_assets.py` 即一次转绿。
- **Tier C0 — P1 输入硬性污染阻断（1 题，`rc=1`）**：
  - `7709037523147132708`（组织与零售人力规划工作流 / 规划门店人力供给）：`附件05_任务单与验收标准.xlsx` XML 含 `deliverables/` 字样，须先脱敏重生成再领题。
- **Tier C1 — P1 能力计数不一致 + 公式缓存缺失（1 题，`rc=1`）**：
  - `7709037514233597737`（商品生命周期管理工作流 / 制定商品退出方案）：`answer=[5/5]` 但 `picks=4, options=4`，且交付物缺 55/2017 公式缓存。
- **Tier C2 — xlsx 公式缓存缺失 / `×/÷` Unicode 运算符误存公式（25 题 = 14 P1 + 11 P2，`rc=1`）**：
  - **P1（14 题）**：`7709037508730277673`, `7709037514233204521`, `7709037514233401129`, `7709037538661568299`, `7709037547016064822`, `7709037467139247926`, `7709037410340359955`, `7709037470616227625`, `7709037467140558646`, `7709037467139329846`, `7709037434089525034`, `7709037491399593782`, `7709037494033534756`, `7709037531722977078`
  - **P2（11 题）**：`7709037508730703657`, `7709037523146166052`, `7709037538740457257`, `7709037455093468971`, `7709037394573659947`, `7709037405282340662`, `7709037467139804982`, `7709037473921797951`, `7709037473921535807`, `7709037446717411108`, `7709037451486793526`
- **Tier D — `7705*` 旧架构模拟污染包（8 题，`rc=1`）**：
  - `7705057877576470281`, `7705056751041941291`, `7705057762959347492`, `7705057317729980175`, `7705057250553859855`, `7705056965387292435`, `7705056400229715748`, `7705057216571592483`
  - 共同问题：含 SWE-2 模拟代答污染、缺失 `tmp/` 表单脚本、其中 3 题仅 4 份输入附件，已隔离至末波按需结构性重做。

### 2.4 离线沉淀池边界（989 题）

平台侧已非待领取态的 **989 题** 统一冻结线上提交动作，不再消耗平台领题名额。其中 **386 题旧 `7705*`** 含历史模拟字段，**严禁直接提交至 Xpert 平台**；全量 989 题仅经脱敏与质量过滤后作为 `zjgulai/sage_workflow` 的离线领域知识与评测候选语料。

---

## 3. 与 `zjgulai/sage_workflow` 的双向供求关系与当前代差分析

### 3.1 双仓定位与双向数据流

- **`zjgulai/sage-asset`（Private）**：零售电商高复杂度业务真题、黄金交付物（GT）、10×7 判分标准与实测证据源。
- **`zjgulai/sage_workflow`（Public，`main` @ `36c3cbd8`）**：AI Agent Skill 全生命周期工作台、L2 自动化考场与 Sanbao Market V2 候选能力供给后台，现托管 **259 catalog skills**（251 技能 + 8 `workflow-*` 编排说明书）、**53 数字员工席位**、**72 S5 强契约脚本** 与 **30 步 `gate.py --full` 门禁**。

```mermaid
flowchart LR
    subgraph ASSET["zjgulai/sage-asset (Private 真题与黄金资产源)"]
        A1["answers/tid 1,179题 GT与10x7判分标准"]
        A2["batches/wave_plan.json 与 96个 s2 二级工作流"]
        A3["s2/s3/roles/skill_desc 专家元数据"]
        A4["docs/retro 复盘规则 与 G1-G3 生产工具链"]
    end

    subgraph WORKFLOW["zjgulai/sage_workflow (Public Skill工作台与L2考场)"]
        W1["xpert/SOURCE_PROVENANCE.json 与 xpert-skills 证据包"]
        W2["eval/tasks/xpert_exam_packs.json 与 xpert_eval_harness.py"]
        W3["org_taxonomy / asset_registry / route_bench 路由基准"]
        W4["under_review_skill/xpert-wave-runner 与 skills 晋升链"]
    end

    A1 -->|"供给1: 离线快照编译 xpert-skills (766 -> 775+)"| W1
    A2 -->|"供给2: A-H八大家族映射 32套L2考卷 (--check)"| W2
    A3 -->|"供给3: 专家先验路由 n=1,313 hit@1=95.89%"| W3
    A4 -->|"供给4: 孵化 xpert-wave-runner 与高价值checklist"| W4

    W1 -.->|"约束1: 公仓脱敏隔离 剔除顶层tmp/.devin/.DS_Store"| A1
    W2 -.->|"约束2: 输入附件零泄漏 xlsx dimension与公式缓存完整"| A1
    W4 -.->|"约束3: 真实实测质检考卷 助收敛184 CATALOG_UNASSIGNED"| A2
```

### 3.2 结构化双向供求契约表

| 方向 | 链路编号 | 源端产物 | 目标端消费者与编译脚本 | 核心契约与验证指标 |
|---|---|---|---|---|
| 正向供给 (`sage-asset` → `sage_workflow`) | S1 · 证据包供给 | `answers/<tid>/` | `xpert/SOURCE_PROVENANCE.json` 离线快照 → `scripts/build_xpert_skill_packages.py` → `xpert-skills/<tid>/` | 当前编译 766 个标准证据包，同步后扩展至 775+ |
| 正向供给 (`sage-asset` → `sage_workflow`) | S2 · L2 考场供给 | `batches/wave_plan.json` + 96 个 `s2` 二级工作流 | `scripts/build_xpert_exam_packs.py` → `eval/tasks/xpert_exam_packs.json` → `skills/_shared/xpert_eval_harness.py` | 全映射入 `A~H` 八大业务家族（`a-market`..`h-enable`）；8×3 正例标杆 + 8×1 跨家族 hard-negative = 32 套考卷（`gate.py` 强制 `--check`）；支撑 `no_skill` / `existing_skill` / `candidate_skill` 三臂对比评测 + `criterion_judge_v1` |
| 正向供给 (`sage-asset` → `sage_workflow`) | S3 · 路由元数据供给 | `(s2, s3, roles, skill_desc)` 元数据 | `scripts/build_org_taxonomy.py`、`scripts/build_asset_registry.py`、`scripts/route_bench.py` | 支撑专家先验路由，基准 `n=1,313`，`hit@1=95.89% >= 0.94` 硬门禁 |
| 正向供给 (`sage-asset` → `sage_workflow`) | S4 · 方法论与 SOP 供给 | `docs/retro/` 与生产工具链 | `under_review_skill/xpert-wave-runner/` 与 `skills/` 目录 | 驱动高价值 checklist 技能晋升（如舆情/危机清单 L2 `24/25` vs `14/25`） |
| 反向约束 (`sage_workflow` → `sage-asset`) | R1 · 公仓脱敏隔离红线 | `zjgulai/sage_workflow` Public 属性 | `zjgulai/sage-asset` 导出与快照同步流程 | 顶层 `tmp/`（含手机号/现场抓取诊断）必须与正式资产层隔离；同步快照剔除顶层 `tmp/`、`.devin/`、`.DS_Store`，对新增 `.xlsx` 执行 PII/凭证扫描 |
| 反向约束 (`sage_workflow` → `sage-asset`) | R2 · L2 考卷无泄漏与可读性契约 | `skills/_shared/xpert_eval_harness.py` | `answers/<tid>/attachments/` 与 `deliverables/` | 输入附件严禁泄漏结论（否则 `no_skill` 基线虚高、考卷失真）；`.xlsx` 必须具备完整 `dimension` 标签与 OOXML 公式缓存 |
| 反向约束 (`sage_workflow` → `sage-asset`) | R3 · 评测飞轮与归图需求 | `zjgulai/sage_workflow` 待办总账（P2） | `zjgulai/sage-asset` 豆包实测与质检通过题库 | 需要更多**经真实豆包实测与平台质检验证**的高区分度考卷接入技能晋升链，辅助收敛 **184 个 `CATALOG_UNASSIGNED`** 节点 |

### 3.3 当前快照代差台账（Drift Ledger）

`zjgulai/sage_workflow` 中的 `xpert/SOURCE_PROVENANCE.json` 仍停留在 **`52f72f25`（1,170 题）**，与 `zjgulai/sage-asset` 最新状态存在四项明确代差，将在 **Wave W4** 集中闭合：

| 代差编号 | 落后维度 | `zjgulai/sage_workflow` 现状（`52f72f25`） | `zjgulai/sage-asset` 最新态 | 风险与影响 |
|---|---|---|---|---|
| D-01 | 题库覆盖缺口 | 1,170 题，缺 `wave_98` 新增 9 题 | 1,179 题，含 `wave_98` 9 题补丁批（`b48d4878`） | `xpert-skills` 停在 766 个，漏掉 9 题后复盘高难标杆 |
| D-02 | 6 道返修题脏版本残留 | 仍是返修前含答案泄漏 / 模拟代答的旧版 | 已在 `ae4d458a` 替换为 6 题无泄漏结构性返修正本 | 若被选入 L2 考卷会导致 `no_skill` 基线虚高、评测失真 |
| D-03 | 文档与档案缺失 | 缺 `docs/retro/2026-12-17-six-rework-retro.md`、`answers/_shared/TASK_QUALITY_GATE.md` 与 `docs/tasks/7709037530175557395.md` | 本轮已完整落盘并闭合 1:1:1 账实索引 | 资产溯源链与质量门禁规则在双仓间不一致 |
| D-04 | 技能门禁版本滞后 | `under_review_skill/xpert-wave-runner/` 尚未吸收 G1~G3 返修门禁 | 12-17 复盘已沉淀 G1 无泄漏、G2 实测真证据、G3 专家权衡与 xlsx 缓存规则 | 下游复用波次运行技能时仍有复发旧坑的风险 |

---

## 4. 仓库分层整理方案（Stage R0 ~ R3）

遵循 KISS 与渐进式低风险重构原则，将仓库治理拆分为四个阶段，先止血上线、再解耦目录、待质检闭环后瘦身、最后固化防漂移门禁：

| 阶段 | 执行时机与状态 | 核心动作 | 验收标准 |
|---|---|---|---|
| **Stage R0 · 止血与账实合一** | 本轮已执行 | ① 从 `HEAD` 恢复 11 项核心 `tmp/` 工具链（`package_template/` 6 文件、`xlsx_common.py`、`xlsxutil.py`、`wave_closeout_check.py`、`wave_status_tool.py`、`wave_runner_sop.md`）；② 对 1,872 项 `tmp/archive/` 与 `tmp/doubao_run_pack/` 执行 `git rm --cached` 退库；③ 补齐 `docs/tasks/7709037530175557395.md`；④ 刷新根 `README.md` 与 `docs/plans/2026-11-28-batch-answer-pack-plan.md`；⑤ `.gitignore` 增补 `venv*/`、`.venv/`、`copies/` 并删除空目录 `copies/`；⑥ 推送 GitHub `origin/main` 对齐 | `git status` 干净；1,179 题三账 `1:1:1` 闭合；`origin/main` 与本地 `HEAD` 对齐 |
| **Stage R1 · 工具链扶正** | Wave W0 后择机单提交完成 | 将 `tmp/package_template/`、`tmp/qa_package.py`、`tmp/xlsx_common.py`、`tmp/xlsxutil.py`、`tmp/wave_closeout_check.py`、`tmp/wave_status_tool.py` 迁入正式目录 `scripts/toolchain/`；在 `tmp/` 保留薄转发 shim 兼容既有 876+799 处 `answers/<tid>/tmp/gen_data.py` 调用 | 实现「正式脚本入 `scripts/`、一次性产物留 `tmp/`」；全仓 `qa_package.py` 与抽样 `gen_data.py` 零破坏运行 |
| **Stage R2 · 返修现场瘦身** | **强前置：2026-12-17 六题平台质检正式通过后** | ① 本地删除已忽略的 `tmp/rework_20261216/venv-formulas/`（释放约 150 MB 磁盘）及全仓 1,186 个 `.DS_Store`；② 对 `tmp/rework_20261216/` 下 `indexeddb_profile*_copy`、`leveldb_dump`、`profile3_records` 及 `tmp/rework_diag/js*`（共约 17 MB 一次性调试快照）执行 `git rm`，仅保留 `submit_result_*.json`、`final_qa_report.*`、`doubao_harvest/original_xlsx/` 审计证据链 | 审计证据链完整可查；仓库与工作区彻底释放约 167 MB 历史调试冗余 |
| **Stage R3 · 门禁自动化** | 与 Stage R1 或 Wave W4 并行落地 | 新增轻量 `scripts/check_repo_integrity.py`，一键校验：① `answers/` ↔ `docs/tasks/` ↔ `docs/tasks/README.md` 1:1:1 闭合；② 核心工具链存在性；③ 顶层目录白名单；④ 敏感文件名拦截 | 单命令退出码 `rc=0`；每次波次 closeout 与跨仓同步前作为必跑前置门禁 |

---

## 5. 待完成任务分波次执行计划（Wave W0 ~ W6）

### 5.1 核心吞吐约束与微批次流水线节拍

- **平台硬并发上限**：Xpert 平台**同时最多持有 3 道作答中题目**。
- **单题标准耗时**：完整走完「领题 → spec 核对 → 填表暂存 → 豆包 2.1 Pro 高推理独立新会话实测 → AX/导出收割四件套 → xlsx dimension/缓存校验 → 回填提交 → 重开 mark 页验『已完成全部题目』」约 **30~50 分钟**（主要瓶颈在豆包推理 15~35 分钟）。
- **3 题微批次（Micro-batch）流水线**：每次固定领 **3 题** 并行启动豆包 2.1 Pro 独立新会话；在豆包跑第 `N` 组 3 题推理的窗口内，本地并行完成第 `N+1` 组 3 题的 G1 无泄漏目检与表单预校验，最大化有效吞吐。
- **领题前实时防空转门禁**：每次领题前**先跑平台实时 `statusType=2` 列表抓取**，动态剔除已被他人领走的题目，严禁对已失效题目做无效整备。

### 5.2 分波次路线总览

| 波次 | 名称 | 目标规模 | 领题占用 | 核心准出标准 |
|---|---|---|---|---|
| **Wave W0** | 门禁清障与离线批修波（**已完成（2027-01-01）**） | 工具链修复升级 + C0/C1/伪公式/缓存定向修复 + 58 题 P2 离线归一 | 不占名额（纯离线，已验收闭合） | **已完成（2027-01-01）**：170/170 道 `wave_plan` 待领题达 `0 FAIL`（108 P0/P1 `0 FAIL / 0 WARN` + 62 P2 `0 FAIL / 2 WARN`），仅余 8 道旧 `7705*` 留置 Wave W5 |
| **Wave W1** | 后复盘标杆首航波 | 9 题（`wave_98`，5 P1 + 4 P2） | 3 微批 × 3 题 | 全链路实测提交零返工；同步跟进 12-17 六题质检结果 |
| **Wave W2** | Tier A 主力 P0/P1 高吞吐收割波 | 103 题（Tier A 87 题 + W0 修毕 P1 16 题） | 按 `s2` 聚类，每批 3 题连跑 | 每题过 G1 三分钟遮 GT 盲检 + 真豆包实测 + 重开 mark 页确认 |
| **Wave W3** | Tier B/C2 P2 元数据现场回填收割波 | 58 题（Tier B 47 + Tier C2-P2 11） | 每批 3 题 | 领题抓取 spec → `qa_package.py` `0 FAIL / 0 WARN` → 真豆包实测提交 |
| **Wave W4** | `zjgulai/sage_workflow` 跨仓同步与门禁升级波 | 双仓联动（独立工作分支 / PR） | 不占名额（可与 W2/W3 穿插） | `xpert-skills` 775+、32 套考卷刷新、`gate.py --full` 30/30 全绿 |
| **Wave W5** | Tier D 旧 `7705*` 残余与返修兜底波 | 8 题 Tier D + `7705056562822024979` 观察项 | 按需触发 | 仅当平台仍开放或触发打回时启动，强制走结构性重做全流程 |
| **Wave W6** | 收官封板与知识沉淀波 | 全量已提交与质检通过题 | 不占名额 | 全账闭合，向 `zjgulai/sage_workflow` 输送最终版质检通过级黄金考卷集 |

### 5.3 各波次详细执行规程

#### Wave W0 — 门禁清障与离线批修波（**已完成（2027-01-01）**，离线，不占领题名额）

- **状态**：**已完成（2027-01-01）**，全部离线技术缺陷已清障并通过全量门禁回归验证。
- **验收交付与实测结果**：
  - `tmp/qa_package.py` 修复单引号工作表名 `×` 与 `<c t="str"><v/></c>` 空串缓存两类误报（负向对照仍严格拦截）；
  - 新增 `scripts/inject_xlsx_formula_cache.py`（OOXML 公式缓存无损注入器）与 `scripts/backfill_p2_meta.py`（领题 5 分钟 P2 元数据快修工具），升级 `tmp/package_template/build_form_assets.py` P2 `[0/0]` 归一逻辑；
  - 定向修复 C0 `7709037523147132708` 输入路径污染、C1 `7709037514233597737` `[4/4]` 能力计数、10 题 `=` 开头伪公式说明文字、7 题（+1 混合题共 8 题）真实漏注 OOXML 公式缓存，以及 58 道 P2 题离线占位归一；
  - 最终门禁实测：平台 178 待领池中 **170/170 道 `wave_plan` 题达 `0 FAIL`**（108 道 P0/P1 `0 FAIL / 0 WARN` + 62 道 P2 `0 FAIL / 2 WARN`），仅余 8 道旧 `7705*` 题留置 Wave W5 按需重做。
- **原执行分解归档（均已闭环）**：
  - **W0.1 · Tier C0 与 Tier C1 单题清障（2 题）**：清除 `7709037523147132708` `附件05_任务单与验收标准.xlsx` 中 `deliverables/` 路径污染；对齐 `7709037514233597737` 能力计数为 `[4/4]`（同步更新 `docs/tasks/7709037514233597737.md`）并补齐公式缓存。
  - **W0.2 · Tier C2 批量公式与缓存修复（25 题 = 14 P1 + 11 P2）**：经 `qa_package.py` 误报修复、10 题伪公式说明去 `=` 及 7 题（+1 混合题共 8 题）OOXML 公式缓存无损注入，全量逐题过检 `0 FAIL`。
  - **W0.3 · P2 现场快修工具链标准化（58 题 = Tier B 47 + Tier C2-P2 11）**：升级 `build_form_assets.py` `[0/0]` 归一逻辑并完成 58 道 P2 题离线占位归一与表单资产重建，落地 `scripts/backfill_p2_meta.py` 领题 5 分钟快修脚本。

#### Wave W1 — 后复盘标杆首航波（9 题，`wave_98` 全高难新包，3 微批 × 3 题）

- **执行顺序**：
  1. 先跑 **5 道 P1**（前 2 微批）：`7709037531724222262`, `7709037418725035817`, `7709037421656510271`, `7709037310394437430`, `7709037424760606518`；
  2. 再跑 **4 道 P2**（衔接入第 2~3 微批）：`7709037498102468388`, `7709037436701478710`, `7709037405281914678`, `7709037385124335402`（领题现场提取平台真实能力选项并回填）。
- **波次目标**：实弹检验 2026-12-17 返修复盘后全新生产的 G1/G2/G3 高难包在真实豆包 2.1 Pro 推理与平台提交全链路的**零返工通过率**，同步查收前序 6 道返修题的平台质检结论。

#### Wave W2 — Tier A 主力 P0/P1 高吞吐收割波（103 题 = Tier A 87 题 + W0 修毕 P1 16 题）

- **组成明细**：Tier A 中 `wave_00` P0（1 题，`7709037534776971049`）+ `wave_01~96` P1（86 题）+ W0 修毕的 Tier C0（1 题）+ Tier C1（1 题）+ Tier C2-P1（14 题）= **103 道 P0/P1 题**。
- **域聚类排序策略**：按平台 `statusType=2` 实时存活头部二级工作流聚类、每批 3 题连跑，同 `s2` 连续作业以复用业务口径审查经验：
  1. 媒体关系（8）→ 2. 推荐搜索（7）→ 3. 产品需求发布（6）→ 4. 商品内容治理（6）→ 5. 门店排班（6）→ 6. 直播场控 / 商家入驻 / 客户咨询（各 5）→ 7. 其余 `s2` 域。
- **强制前置动作（G1 三分钟遮 GT 盲检）**：每题上传豆包前，必须遮蔽 GT 盲检 5 份输入附件的备注列、规则说明与示例行，确认零结论泄漏；如发现 12-17 复盘前的旧包存在泄漏，**当场中性化输入附件并重算校验后再上传豆包**。

#### Wave W3 — Tier B/C2 P2 元数据现场回填收割波（58 道 P2 题 = Tier B 47 + Tier C2-P2 11）

- **标准流水线（每批 3 题）**：
  1. 领题后立刻运行 mark 页 spec 提取器，抓取官方 `skill描述 / 对应岗位 / 能力多选列表`；
  2. 写入 `answers/<tid>/tmp/spec.json` 并按任务核心动词精准勾选 `ability_pick`；
  3. 执行 `build_form_assets.py` 重生成表单资产 → 运行 `python3 -B tmp/qa_package.py` 确认达 **`0 FAIL / 0 WARN`**；
  4. 填表暂存 → 启动豆包 2.1 Pro 高推理独立新会话实测 → 收割四件套并检验 xlsx `dimension` 与公式缓存 → 回填提交并重开 mark 页验证「已完成全部题目」。

#### Wave W4 — `zjgulai/sage_workflow` 跨仓快照同步与门禁升级波（双仓联动，独立工作分支 / PR）

- **W4.1 · 脱敏快照增量同步**：从清洗后的 `zjgulai/sage-asset` `HEAD` 增量同步至 `sage_workflow/xpert/`，更新 `SOURCE_PROVENANCE.json` 来源 SHA，纳入 6 题无泄漏返修正本、`wave_98` 9 题、最新实测提交四件套、`docs/tasks/7709037530175557395.md`、`answers/_shared/TASK_QUALITY_GATE.md` 与 `docs/retro/2026-12-17-six-rework-retro.md`；同步过程强制剔除顶层 `tmp/`、`.devin/`、`.DS_Store`，并对新增 `.xlsx` 执行公仓 PII / 凭证扫描与脱敏校验。
- **W4.2 · 证据包与 L2 考卷重编**：在 `zjgulai/sage_workflow` 独立分支重跑：
  - `python3 scripts/build_xpert_skill_packages.py`（推动 `xpert-skills` 从 **766 → 775+**）；
  - `python3 scripts/build_xpert_exam_packs.py`（刷新 A~H 八大家族 **32 套 L2 考卷**，剔除任何存在历史泄漏风险的旧样本）。
- **W4.3 · 门禁回流与全量回归**：将 2026-12-17 返修复盘提炼的 G1~G3 门禁与 xlsx 公式缓存规则回流至 `sage_workflow/under_review_skill/xpert-wave-runner/`（同步更新 `SKILL.md` 与 `references/pitfalls.md`），并跑通 `python3 scripts/gate.py --full` 达 **30/30 全绿** 后提 PR 合入。

#### Wave W5 — Tier D 旧 `7705*` 残余题与质检返修兜底波（8 题 Tier D + `7705056562822024979` 观察项）

- **按需触发条件**：仅当 Wave W1~W3 全部收割完毕后，平台仍开放上述 8 道 `7705*` 题，或历史已提交池（含 `7705056562822024979` 及 12-17 六题）触发平台质检打回时启动。
- **零妥协红线**：严格执行 2026-12-17 结构性重做全流程——重写 `gen_data.py` 补齐标准 5 份输入附件、彻底清除 SWE-2 模拟代答污染、按 G1/G2/G3 重塑专家权衡与 10×7 判分标准、跑通真实豆包 2.1 Pro 实测——**严禁直接提交旧包**。

#### Wave W6 — 收官封板与知识沉淀波

- **全量对账与索引封板**：拉取平台最终「已提交 & 质检通过」清单，同步更新 `batches/wave_plan.json`、`docs/tasks/README.md` 与 `scripts/verdicts.json`，并运行 Stage R3 的 `scripts/check_repo_integrity.py` 完成封板校验。
- **双仓价值闭环**：向 `zjgulai/sage_workflow` 输送最终版「平台质检通过级（真机实测）」黄金考卷集，直接输入 `xpert_eval_harness.py` 三臂评测飞轮，赋能高价值技能从 `under_review_skill/` 晋升至 `skills/` 并辅助收敛剩余 **184 个 `CATALOG_UNASSIGNED`** 节点。
