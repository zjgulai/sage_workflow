---
title: 待领取 766 题答案包批量生成方案
doc_type: plan
module: xpert
status: completed
created: 2026-11-28
updated: 2027-01-01
owner: self
source: ai
---

# 待领取 766 题答案包批量生成方案

## 0. 结论

答案包的实质内容（提示词、5 份输入附件、golden、交付物、10×7 rubrics、理想步骤）**全部由我们自撰，不依赖领题**。领题上限只卡住「表单上传 + 豆包实验」环节。因此 766 题可在今天开始批量生成答案包，额度恢复后只需做「spec 校验 + 填表 + 豆包实验 + 提交」。

唯一的平台依赖字段是 **「本 Task 对应的 Skill 能力（多选）」的选项列表** 和若干 meta 字段（skill描述/对应岗位）。这两项按 (二级Skill, 三级Skill) 组合复用：

| 覆盖 | 题数 | 说明 |
|---|---|---|
| 精确命中（s2+s3 均在资产库） | **444** | 能力选项、skill描述、岗位全部可预制 |
| 二级命中、三级未见 | **311** | 内容包可生成；能力选项/meta 领题时补 |
| 完全未见 | **11** | 同上，且首题需人工核对表单结构 |
| 合计 | 766 | 去重后 455 个 (s2,s3) 组合、96 个二级工作流 |

## 1. 现状盘点（已核实）

- `source/xpert-task-7704882673312255744-topic-tables.xlsx`「待领取」sheet：766 行 × 5 列（题目ID/industry/last_answer_comment/二级Skill/三级Skill），last_answer_comment 全为空。
- 资产库已有 297 个 (s2,s3) 的 skill 元数据索引（来自 `answers/*/tmp/spec.json` + `answer.json`）。
- 表单可填字段（非 meta/非豆包区）：能力多选、提示词、提示词附件、长附件说明×2、理想步骤、golden、理想回复附件、rubric×10、难度、联网×2。
- 已验证流水线 ×5 题全部「已完成全部题目」，豆包评级均优秀。
- `batches/batch_registry.json` 已有全量任务注册表（id/industry/skill2/skill3）。

## 2. 分层方案

### Layer 0 · 基础设施（先做，一次性）

1. **波次清单**：新建 `batches/wave_plan.json`，把 766 题分配到 wave（每波 10~15 题），排序规则见 §3。
2. **题目状态机**：`pending → generating → ready → spec-pending → claimed → doubao-run → submitted`，写入 wave_plan.json 每题 status 字段。
3. **生成模板固化**：把最近一批验证过的产物抽成 `tmp/package_template/`：
   - `spec.json` schema（tid/s2/s3/industry/skill_desc/roles/ability/prompt/attach_list/long_attach1/steps/golden）
   - `gen_data.py` 骨架（产出 5 份输入 xlsx + stats.json 数字自洽）
   - `gen_task_answer.py` 骨架（产出 answer.json 94 行 + rubrics_fill.json）
   - `xlsx_common.py`、`fill_task.js`、`upload_files.js`（按 tid 参数化）
4. **质量门禁脚本** `tmp/qa_package.py`：校验每题答案包——answer.json=94 行且必填项非空、attachments/=5 xlsx、deliverables/=1 xlsx、目录仅含约定子目录、rubric 恰 10 组×7 字段、stats.json 数字与 deliverable 抽查一致。

### Layer 1 · 批量生成（现在即可做，不依赖领题）

**优先级排序**：

- **P0 · 同 skill 复用（4 题）**：`7709037448730300203`、`7709037476782739236`（提交危机口径审批）、`7709037477777084196`、`7709037534776971049`（跟踪受影响客户处置）。领域规则、能力勾选、rubric 结构全部继承，最快。
- **P1 · 元数据命中（444 题）**：按 s2 聚类成波。头部域：媒体关系 15、产品需求发布 14、客户生命周期 14、内容审编 13、关务合规 12、数据合规 12、推荐搜索 12、商家入驻 11、下架召回 11、市场进入 11。同 s2 内共享 BRAND_BIBLE/行业规则/数据口径，边际成本递减。
- **P2 · 元数据未命中（322 题）**：照常生成全部内容包，spec.json 中 ability/skill_desc/roles 留空并标记 `spec-pending`；领题时补齐（预计每题 +5~10 分钟）。11 个完全未见 skill 的首题安排人工盯 spec 提取。

**单题产出标准**（与已提交 5 题一致）：

```
answers/<tid>/
├── TASK.md                    # 题档摘要
├── answer.json                # 94 行（10 rubric×7 + 24 业务字段；豆包区留空待实测）
├── attachments/               # 5 份输入 xlsx（提示词附件）
├── deliverables/              # 1 份 golden 交付物 xlsx
└── tmp/
    ├── spec.json / gen_data.py / gen_task_answer.py
    ├── rubrics_fill.json / stats.json / xlsx_common.py
    └── fill_task.js / upload_files.js   # 领题后直接用
```

**生成方式**：沿用子代理并行模式，每波 3~5 个 s2 域、每域 1~3 题，单波 10~15 题。每题一个子代理，产出后跑 `qa_package.py` 门禁，不合格打回。

**节奏建议**：不追求一次做完 766。先做 P0 + P1 头部域（约 100~150 题、10~15 波），覆盖主力工作流；P2 随领题进度穿插补齐。

### Layer 2 · 领题上传（额度恢复后）

每波领 3 题（平台作答中上限），单题流程：

1. 领题 → mark 页提取 spec（校验 s2/s3 未漂移、能力选项数、表单结构）。
2. 与预制包 diff：内容一致 → 直接 `fill_task.js` + `upload_files.js`（localhost:18923 须在跑）；`spec-pending` 题补能力选项+meta 后再填。
3. 暂存验证时间戳 → 生成豆包实验材料到 `tmp/doubao_prompt_pack_<日期><序号>/`。
4. 豆包工作并行跑 2~3 会话 → `agent-desktop` AX 收割（输出全文/耗时/分享链接/附件）。
5. 回填豆包区 8 字段 → 暂存 → 提交 → 重开 mark 页验证「已完成全部题目」。
6. 归档：TASK.md + `docs/tasks/<tid>.md` + README 索引 + answer.json 豆包节 + source 工作簿状态列。

单题领题→提交约 30~60 分钟（瓶颈在豆包 15~35 分钟，可并行）。

### Layer 3 · 同步与 git

- 每提交一题即归档并 commit；按波次 push。
- `batches/wave_plan.json` 随状态变更更新；`docs/tasks/README.md` 保持唯一索引。

## 3. 波次排序规则

1. P0 四题同 skill 优先（复用度最高）。
2. P1 内按 s2 题量降序聚类：媒体关系(15) → 产品需求发布(14) → 客户生命周期(14) → 内容审编(13) → 关务合规(12) → 数据合规(12) → 推荐搜索(12) → 商家入驻(11) → 下架召回(11) → 市场进入(11) → 其余 86 个 s2。
3. P2 穿插在对应 s2 波次中（同域生成时一并产出，标记 spec-pending）。
4. 每波控制在 10~15 题，避免单波风险集中。

## 4. 风险与对策

| 风险 | 对策 |
|---|---|
| 领题时发现 s2/s3 被平台改动或题目下架 | spec 提取时校验，不匹配则该题作废、wave_plan 标记 abandoned，重生成替补 |
| MISS 题能力选项与预估不符 | 本就不预估，领题时以 mark 页实际选项为准回填 |
| mark 页个别 skill 表单字段有差异 | 首题新域人工核对 spec；qa_package 增加字段清单 diff |
| 并发生成写冲突 | 每子代理独立 tid 目录；共享文件（_shared、索引）由主会话统一改 |
| 生成质量参差 | qa_package 门禁 + 抽查数字自洽（stats.json 可复算） |
| 豆包实验产出不理想 | 评级非优秀不阻塞提交（如实记录），但优先重跑一次 |

## 5. 决策记录（2026-11-28 用户确认）

1. **波次规模**：先小波 3~5 题验证模板，再放量。
2. **范围**：P0+P1 头部域先行（约 100~150 题）。
3. **P2 时机**：322 道元数据未命中题现在生成内容包，领题时补能力选项+meta。
4. **模板先行**：先固化模板和门禁再放量。

## 6. 执行状态

> **结项说明（2027-01-01）**：本计划对应的预制包批量生成阶段已全部完成。`batches/wave_plan.json` 中的 `wave_00~wave_98`（共 **775 题**，100% 覆盖平台待领取池 **178/178 题**）均已达到 `ready` 状态（以下条目保留为 2026-11-28 首波历史快照）。后续返修复盘后的仓库分层整理、`zjgulai/sage_workflow` 跨仓同步及豆包 2.1 Pro 实测提交波次规划，统一交接至 [docs/plans/2027-01-01-repo-cleanup-and-wave-execution-plan.md](./2027-01-01-repo-cleanup-and-wave-execution-plan.md) 执行。

- [x] `batches/wave_plan.json`：766 题 / 97 波 / P0=4 P1=440 P2=322，状态机 pending→…→submitted
- [x] `tmp/package_template/`：spec.example.json + gen_task_answer.py + xlsx_common.py + build_form_assets.py + fill_task.js（__TID__ 占位）+ README.md
- [x] `tmp/qa_package.py`：结构/94行/70rubric/5附件/表单资产门禁，已在旧包上校准
- [x] wave_00（P0 四题）**已完成**：4/4 qa=0 FAIL，commit `6cedc4f`，状态 ready
  - 7709037448730300203 危机口径审批：FM-02辅食机温控偏差 L2质量事件
  - 7709037476782739236 危机口径审批：CS-200安全座椅卡扣失效 L3安全事件
  - 7709037477777084196 客户处置：NB-DB01纸尿尿裤甲醛召回 1,288单
  - 7709037534776971049 客户处置：TK-100积木零件脱落安全召回 711单
- [x] 模板修正：fill_task.js BASE 尾斜杠；ability_pick 索引语义确认
- [ ] wave_01（媒体关系 15 题）待发令
