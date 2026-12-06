---
title: ADR-0004 外部 Skill 全生命周期精炼工作台与 Sanbao 受控上线管道
doc_type: architecture
module: lifecycle
topic: external-skill-refinery-workbench
status: stable
created: 2026-12-06
updated: 2026-12-06
owner: self
source: human+ai
---

# ADR-0004: 外部 Skill 全生命周期精炼工作台与 Sanbao 受控上线管道

## Problem

当前平台已打通存量 81 个正式 Skill 向 `zjgulai/Sanbao`（`generic-skill-catalog-v1`）的编译与分发，但距离「所有外部 Skill 都经由本工作台完成收编、体检、优化、迭代并高质量上线到 Sanbao」仍存在六处结构性断层：

1. **无外部收编与去重入口**：`/lifecycle` 仅能只读展示仓内已有目录。外部待收编资产（`sanbao-alignment.json` 中待物化的 296 项、本机 `~/.agents/skills` 与 `~/.claude/skills` 约 80 个自创候选、`Career/skill-library` 12,871 项、GitHub 链接或 ZIP 上传包）没有统一导入管道，也无法自动拦截与现有 81 个正式 Skill 的同源双胞胎碰撞。
2. **安全与质量门禁停留在人工/命令行**：`lute-skills-security-validator` 仅有说明文档而无可执行扫描器；提示注入、隐藏零宽字符、危险命令、凭证读取、私有品牌词（如 Momcozy）耦合以及 Sanbao `ADR-0159`（`DSH`/`~/.dsh` 品牌与宿主路径清零）无法在入库瞬间自动阻断。
3. **缺少在线精炼与原子规则保真台账**：外部 Skill 改写（补齐中文触发词、`when_not_to_use`、祈使语态改造、长正文拆分 `references/`）缺少前后端一体化的版本对比（Diff）、原子规则核销（`MIGRATED` / `REWRITTEN` / `DROPPED`）及 Sanbao 60K 单文件实时预览。
4. **缺少增量路由碰撞沙盒（What-If Routing Sandbox）**：新外部 Skill 合入前无法在工作台内秒级模拟「81 + 候选」全库 IDF 变化，存在新技能挤占存量技能 `hit@1` 或引发 `avoid_leak` 退化的盲区。
5. **Git 权威源与生产容器只读挂载悖论**：线上 `workflow.sagegogo.com` 将 `./skills` 与 `./under_review_skill` 以 `:ro` 只读挂载；若工作台直接写仓库目录会触发 `Read-only file system` 崩溃，若仅写 SQLite 又会导致线上状态与 Git 唯一事实源撕裂。
6. **工作台自身工程质量保障不足**：SQLite 表变更未走严格 Alembic 迁移校验；耗时扫描/评测任务缺少异步超时隔离与 LLM 预算硬熔断；上线后缺少拉取遥测与坑点回流（M7 Retro）闭环。

## Decision

将本平台从「静态目录与只读看板」升级为 **外部 Skill 精炼与发布控制面（Skill Refinery Workbench）**，确立五项核心架构决策：

1. **双平面存储模型（可写精炼沙盒 + Git 权威发布源）**：
   - 所有外部导入、多轮改写、安全体检、路由仿真与评测均运行在可写持久卷 `data/refinery/<submission_id>/rev-<N>/` 与 Alembic 管理的 SQLite 状态表（`skill_submissions`、`skill_revisions`、`skill_gate_runs`、`skill_rule_ledgers`、`skill_retro_events`）中，**绝不在运行时直接裸改 `:ro` 的 `skills/` 或 `under_review_skill/`**。
   - `skills/` 保持 Git 唯一正式源地位；精炼沙盒中的候选只有通过全部硬门禁后，才通过受控发布事务进入正式源。

2. **六道 Fail-Closed 精炼门禁流水线（G1–G6）**：
   - **G1 收编分诊与同源去重**：支持四类输入源（ZIP/文件夹上传、Markdown/GitHub URL 抓取、`sanbao-alignment` 待物化队列一键拉入、本机外部盘点清单导入），自动计算与存量目录的 BM25 + 正文 Jaccard 重叠度，强制执行 `skill-forge` 四选一裁决（`create_new` / `merge_into_existing` / `doc_only` / `reject`）。
   - **G2 安全与宿主主权扫描（Security & Sovereignty Spector）**：将 `lute-skills-security-validator` 实装为确定性 Python 引擎（AST + 规则 + 编码检测），逐行扫描提示注入、隐藏指令、凭证/隐私访问、危险 Shell/外网调用、私有品牌硬编码及 `DSH`/`~/.dsh` 宿主耦合；`P0` 或未豁免 `P1` 一律阻断。
   - **G3 结构与六维静态医生（Schema & Quality Doctor）**：内嵌运行 `validate-skill.py --strict`（0 error）、确定性六维打分（`>= 85`）以及 Sanbao 分发硬边界预检（`SKILL_ID <= 63` 字符、自包含编译后 `SKILL.md <= 60,000` 字符、离线包 `<= 16` 个纯 UTF-8 文件且 `<= 262,144` 字符）。
   - **G4 原子规则迁移保真（Rule Fidelity Ledger）**：凡对外部原稿执行重写、瘦身或合并，必须对提取出的定量阈值、约束与红线逐条登记 `MIGRATED` / `REWRITTEN` / `DROPPED`；存在未处置项或无理由 `DROPPED` 时阻断晋升。
   - **G5 增量路由碰撞沙盒（What-If Routing Sandbox）**：强制为候选技能配置 `>= 3` 条真实口吻正例与 `>= 2` 条易混近邻负例，在内存中构建 `存量目录 ∪ {候选}` 执行 `bm25_search` 仿真；要求候选正例 `hit@1 = 100%` 且存量 408+ 基准用例 `REGRESS = 0`。
   - **G6 分级行为验收与预算硬熔断（Graded Eval）**：按三轴判级执行 `L1`（确定性契约断言）、`L2`（拆分低复杂度单维判者 + 单任务 USD/Token 硬熔断器的双/三臂任务验证）或 `L3`（结构化人工核销单）。

3. **双模晋升与 Sanbao 发布闭环（Local Git Commit vs Cloud Patch + Canary Overlay）**：
   - **本地仓库可写模式**：G1–G6 全绿并获人工确认后，一键执行原子晋升事务——落盘 `skills/<id>/`、合入 `eval/routing-bench-parts/`、归位 `AGT-XXX` 数字员工、串行重跑 `sync_skills -> sync_runtime_registry -> build_org_taxonomy --in-repo-refresh -> build_presets -> compile_sanbao_market -> gate.py`，产出一个原子 Git 提交。
   - **云端只读容器模式（`workflow.sagegogo.com`）**：导出可直接 `git am` 或创建 GitHub PR 的签名 **Promotion Bundle**；同时支持管理员显式开启有时效（TTL）的 **Canary Market Overlay**（存于 `data/market_overlay/`，合并投影至 `/api/market/v1/skills.json` 并标注 `releaseStage: "canary"`），待 Git 主仓合流部署后自动收敛归零。

4. **M7 上线后遥测、坑点回流与引用安全退役**：
   - 在 `/api/market/v1/skills/{id}/SKILL.md` 与 `/bundle.zip` 记录无隐私聚合拉取计数与版本分布。
   - 提供结构化 **Retro 坑点收件箱**（现象 → 根因 → 对策 + 复发计数）；同类坑点复发 `>= 2` 次一键在精炼沙盒拉起 `rev-(N+1)` 回炉迭代单。
   - 退役前自动扫描 `presets/`、`workflows.json`、`routing_rules.yaml` 与 `graph-node-map.csv` 引用依赖，存在未解绑下游引用时阻断归档至 `archive/`。

5. **工作台自身质量底座（Workbench Meta-QA）**：
   - 强制 Alembic 版本化迁移门禁（CI 校验空库 `alembic upgrade head` 与存量库升级零差异）。
   - 基于 SQLite WAL 的受控后台任务执行器（幂等键、单任务硬超时、失败可重入、LLM 预算上限锁）。
   - 前后端契约通过单一高层 API + Playwright 状态机冒烟门禁统一守卫，严禁引入任何静态 Mock 假数据。

追踪：Spec #23（`docs/product/external-skill-refinery-workbench-v1.md`）；Tickets #24–#30（`docs/plans/external-skill-refinery-tickets.md`）。

## Alternatives considered

- **方案 A：让线上 FastAPI 直接读写容器内 `/app/skills` 并自动 `git push`**：否决。线上容器注入 Git 私钥与放开 `:ro` 卷会导致任意代码执行漏洞直接污染主仓供应链，违反最小权限与部署安全红线。
- **方案 B：放弃 Web 工作台写操作，全部靠开发者在本地 CLI 手工跑十几个脚本**：否决。外部待收编候选超 370+ 项，纯 CLI 缺乏同源碰撞可视化、逐行安全标红、规则保真核销与路由沙盒交互，人工心智负担极高且易漏跑同步脚本导致主干漂移。
- **方案 C：引入 Redis + Celery + Postgres 重型微服务栈承载工作台**：否决。本平台是面向团队内部的精炼控制面，并发写入低而确定性门禁要求极高；SQLite WAL + 受控子进程池已能零外部运维负担满足幂等、超时与持久化需求（符合「最简单可靠实现」原则）。

## Consequences

- **正面**：所有外部 Skill 从「杂乱散落、手工搬运」变为「单入口收编 → 六道自动化门禁精炼 → 零回归发布至 Sanbao 市场 → 线上回流迭代」的工业化流水线；只读生产容器与 Git 唯一事实源彻底和解。
- **代价**：后端需补齐 Alembic 严格迁移链与 `data/refinery/` 沙盒存储管理；`/lifecycle` 前端将从纯展示页升级为多阶段交互工作台（收编队列、精炼详情、路由沙盒、发布与回流面板）。
- **风险控制**：任何可选的 AI 辅助改写与 L2 评测默认关闭自动触发，必须显式设定单次 Token/USD 硬上限并由人工点击确认后执行，杜绝后台隐式消耗成本。
