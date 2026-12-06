---
title: 外部 Skill 全生命周期精炼工作台与 Sanbao 上线管道规格说明
doc_type: spec
module: lifecycle
topic: external-skill-refinery-workbench
status: active
created: 2026-12-06
updated: 2026-12-06
owner: self
source: ADR-0004
---

# Spec: 外部 Skill 全生命周期精炼工作台与 Sanbao 上线管道

> 架构依据：`docs/adr/ADR-0004-external-skill-refinery-workbench.md`
> 追踪入口：GitHub Spec #23 · Tickets #24–#30（`docs/plans/external-skill-refinery-tickets.md`）
> 配套规范：`docs/workflows/skill-lifecycle-workflow.md` · `docs/universal-skill-schema.md`

---

## Problem Statement

目前平台虽然已经能够把仓内现有的 81 个正式 Skill 编译并发布到 `zjgulai/Sanbao` 桌面端的扩展市场（`generic-skill-catalog-v1`），但对于生态内大量待接入的**外部 Skill**（包括 `sanbao-alignment.json` 中待物化的 296 个历史技能、本机 `~/.agents/skills` 与 `~/.claude/skills` 中约 80 个自创业务技能、`Career/skill-library` 与 `skills-genspark` 候选库、第三方 GitHub 技能或本地上传 ZIP），工作台仍处于「只能看、不能炼、不能发」的半闭环状态：

- 维护者无法在 Web 工作台中导入外部 Skill，也无法自动获知该外部 Skill 是否与现有正式目录撞车重叠。
- 安全风险（提示注入、隐藏指令、凭证读取、危险命令、`DSH`/`~/.dsh` 历史宿主耦合、私有品牌词泄漏）缺乏可执行自动扫描器，只能靠肉眼排查。
- 针对触发词缺失、缺少负向边界、正文超长、缺少 I/O 契约等质量缺陷，工作台内没有「修改 → 前后 Diff → 原子规则保真核销 → Sanbao 60K 单文件与 16 文件离线包实时预览」的闭环工坊。
- 候选 Skill 合入前无法在页面上做增量路由碰撞仿真（What-If Routing），一旦盲目入库极易挤占存量技能命中率。
- 生产环境容器对 `skills/` 采用只读挂载（`:ro`），缺少「可写精炼沙盒 → Promotion Patch/PR 导出 + 可选灰度 Overlay → Git 主仓权威收敛」的工程化发布事务。
- 上线到 Sanbao 后缺少拉取观测、实战坑点（Retro）回流重修与引用安全的退役机制。

---

## Solution

基于现有 Next.js 15 + FastAPI + SQLite 架构，将 `/lifecycle` 与 `/diagnostic` 升级为完整的 **Skill 全生命周期精炼工作台（Skill Refinery Workbench）**，打通 **「多源收编 → 安全与结构双检 → 在线重构与规则保真 → 增量路由碰撞沙盒 → 分级评测 → 受控发布至 Sanbao → 遥测与坑点回流」** 七步端到端管道：

```text
[外部源: 上传ZIP / GitHub或MD粘贴 / Sanbao对齐队列 / 本机盘点清单]
        │
        ▼
  Stage 0: 收编与同源分诊 (Intake & Twin Triage)
        │  自动计算 BM25 + 正文重叠度 → 四选一: 新建 / 合并改进现有 / 仅留文档 / 拒绝
        ▼
  Stage 1: 安全与结构体检 (Security Spector + Schema Doctor)
        │  可执行 AST/正则/编码扫描 (P0/P1=0) + validate-skill --strict + 六维分 + Sanbao 体积边界
        ▼
  Stage 2: 精炼工坊与规则核销 (Refinery Studio & Atomic Rule Ledger)
        │  在线多版本修订 + 双栏 Diff + 原子规则(MIGRATED/REWRITTEN/DROPPED) + Sanbao 60K 实时编译预览
        ▼
  Stage 3: 增量路由沙盒与分级评测 (What-If Routing + L1/L2/L3 Eval)
        │  候选 >=3 正 + >=2 负用例 → 81+1 全库仿真 (Hit@1=100% & REGRESS=0) + 预算熔断型评测
        ▼
  Stage 4: 受控晋升与 Sanbao 上线 (Atomic Git Release / Cloud Patch & Canary Overlay)
        │  六门禁全绿 → 本地一键写盘重编过 gate.py / 云端导出 Git Patch 包 + 可选 Canary Overlay
        ▼
  Stage 5: 市场观测、坑点回流与安全退役 (Telemetry, Retro Inbox & Safe Archive)
           Sanbao 拉取计数 + 坑点复发 >=2 自动拉起下一版修订 + 下游引用零断链退役检查
```

---

## User Stories

1. As a skill maintainer, I want to import an external skill via `.zip`/folder upload, raw `SKILL.md` paste, GitHub directory URL, or directly from the `sanbao-alignment` pending queue, so that every external skill enters one standardized refinery pipeline.
2. As a skill maintainer, I want the workbench to automatically compute similarity against all active skills upon intake and recommend `create_new`, `merge_into_existing`, `doc_only`, or `reject`, so that I never accidentally introduce duplicate twin skills into Sanbao's routing space.
3. As a security reviewer, I want every imported revision to be automatically scanned for prompt injection, zero-width/hidden directives, credential access, dangerous shell/network calls, PII/private brand names, and legacy `DSH`/`~/.dsh` host coupling with file-and-line highlights, so that unsafe or sovereignty-violating skills are blocked before incubation.
4. As a skill author, I want an automated Structure & Six-Dimension Quality Doctor report showing exact deductions (frontmatter, CSO trigger coverage, `when_not_to_use` boundaries, imperative voice, body length vs complexity, I/O contract completeness, and Sanbao `<=60K` / `<=16`-file bounds), so that I know exactly what to fix without running CLI scripts manually.
5. As a skill author, I want an interactive Refinery Studio where I can create new revisions (`rev-1`, `rev-2`, ...), apply deterministic normalizations (strip legacy host strings, scaffold frontmatter/README/manifest, extract I/O contracts) or optional budget-capped AI trigger/structure suggestions, and inspect a side-by-side diff against the original external source.
6. As a quality auditor, I want an Atomic Rule Fidelity Ledger that extracts quantitative thresholds, constraints, and red lines from the source skill and requires each rule to be marked `MIGRATED`, `REWRITTEN`, or `DROPPED` (with mandatory justification), so that refactoring never silently loses domain expertise.
7. As a skill author, I want a live Sanbao Distribution Preview pane inside the studio showing the exact compiled `<=60K` self-contained `SKILL.md` and `<=16` UTF-8 bundle file manifest in real time, so that I can verify how Sanbao Desktop will install and render the skill before promotion.
8. As a routing engineer, I want a What-If Routing Sandbox where I define `>=3` natural-language positive queries and `>=2` hard-negative neighbor queries for the candidate skill and simulate `active_catalog ∪ {candidate}` in one click, so that I can verify `100%` positive `hit@1`, `0%` `avoid_leak`, and `0` regressions on existing catalog skills.
9. As a routing engineer, I want the sandbox to display the top-5 competing skills and token-weight contributions whenever a candidate query misses or causes a regression on an existing skill, so that I can sharpen trigger boundaries in seconds.
10. As an evaluation lead, I want to assign each submission an evaluation grade (`L1` objective contract/script assertions, `L2` real-task/case-pack comparison, or `L3` structured human review checklist) based on the 3-axis rubric and record immutable pass/fail evidence on the revision.
11. As an evaluation lead, I want any optional `L2` LLM task/judge run triggered from the workbench to require a pre-registered max USD/token cap, use split low-complexity structured judgments, and hard-stop immediately if the cap is reached, so that runaway retry costs never recur.
12. As a taxonomy curator, I want to assign the refined skill to its Sanbao scenario (`a-market`..`h-enable`), sub-scenario, and digital employee roles (`AGT-001..050`) inside the workbench before promotion, so that presets and playbooks update automatically upon release.
13. As a release manager, I want a Promotion Readiness Gate board that stays locked until all 6 gates (`Triage`, `Security`, `Schema/Eval >=85`, `Rule Fidelity`, `What-If Routing 0-Regress`, `Graded Verification + Expert Mapping`) are green on the current revision SHA, so that sub-standard skills can never reach Sanbao.
14. As a release manager running locally on a writable Git checkout, I want a one-click "Promote & Rebuild Catalog" action that atomically writes `skills/<id>/`, appends the routing cases, refreshes `skills_structure.csv`, `skill_runtime_registry.yaml`, `org_taxonomy.json`, `presets/`, and `market_catalog.json`, and runs `gate.py`, so that promotion takes 10 seconds instead of 8 manual CLI steps.
15. As a release manager operating on the read-only production server (`workflow.sagegogo.com`), I want to download a deterministic Git Promotion Bundle (`.patch` / `.zip` ready for `git am` or PR) and optionally toggle a time-bounded Canary Overlay on `/api/market/v1/skills.json`, so that cloud refinement never crashes on `:ro` volumes and never diverges permanently from Git.
16. As a product operator, I want privacy-safe pull telemetry on Sanbao Market endpoints (`SKILL.md` preview fetches and `bundle.zip` downloads by skill and version) and a Retro Pitfall Inbox where recurring production pitfalls (`count >= 2`) spawn a new refinery revision in one click, so that post-launch skills continuously evolve.
17. As a governance maintainer, I want a Safe Deprecation analyzer that checks `presets/`, `workflows.json`, `routing_rules.yaml`, and graph edges for active consumers before archiving a skill, so that retiring a skill never leaves broken references.
18. As a platform engineer, I want all workbench database tables managed by verified Alembic migrations and all multi-second inspection/simulation jobs executed with explicit timeouts, idempotency keys, and structured error codes, so that the workbench itself remains rock-solid under heavy batch intake.

---

## Implementation Decisions

### 1. 状态机与领域模型（Refinery Lifecycle State Machine）

外部 Skill 进入工作台后遵循封闭、可审计的七态流转，每次内容修改生成不可变的新 `revision`（旧 `gate_runs` 对新 `content_sha256` 自动失效，严禁旧绿灯冒充新版本证据）：

```text
ingested ──(G1 分诊通过)──▶ triaged ──(G2/G3 扫描完成)──▶ refining
   │                                                        │
   ├─(G1 判 doc_only/reject)─▶ closed_rejected              ├─(编辑产生新 rev-N)─↺
   │                                                        ▼
   │                                                    verifying (G4+G5+G6 全部绿灯)
   │                                                        │
   │                                           ┌────────────┴────────────┐
   │                                           ▼                         ▼
   │                                   canary_staged             promoted_to_git
   │                                (云端灰度 Overlay)        (已合入 skills/ 正式池)
   │                                           └────────────┬────────────┘
   │                                                        ▼
   └──────────────────────────────────────────────▶ archived (退役留底)
```

### 2. 数据库与可写沙盒存储契约（Alembic + `data/refinery/`）

- **文件沙盒布局**：`data/refinery/<submission_id>/rev-<rev_num>/bundle/` 保存该版本的完整 UTF-8 文件树；`source_snapshot/` 只读保留最初导入的外部原稿用于 Diff 与规则核销。
- **核心关系表（全部纳入 Alembic 版本迁移）**：
  - `skill_submissions`：`id`、`slug`、`target_skill_name`、`intake_source_type`（`upload_zip` | `paste_md` | `github_url` | `sanbao_alignment` | `local_inventory`）、`intake_source_ref`、`triage_decision`（`pending` | `create_new` | `merge_existing` | `doc_only` | `reject`）、`merge_target_skill`、`eval_grade`（`L1` | `L2` | `L3`）、`assigned_scenario`、`assigned_sub`、`assigned_experts`（JSON 数组）、`state`、`current_revision_id`、`created_by`、`created_at`、`updated_at`。
  - `skill_revisions`：`id`、`submission_id`、`rev_number`、`bundle_sha256`、`compiled_md_sha256`、`compiled_md_chars`、`bundle_file_count`、`parent_revision_id`、`change_note`、`created_at`。
  - `skill_gate_runs`：`id`、`revision_id`、`bundle_sha256`、`gate_kind`（`triage_dedup` | `security_spector` | `schema_doctor` | `rule_fidelity` | `routing_sandbox` | `graded_eval`）、`status`（`pass` | `warn` | `fail` | `running`）、`score`、`findings_json`、`metrics_json`、`duration_ms`、`cost_usd`、`created_at`。
  - `skill_rule_ledgers`：`id`、`submission_id`、`revision_id`、`rule_code`、`source_Anchor`、`rule_text`、`disposition`（`UNRESOLVED` | `MIGRATED` | `REWRITTEN` | `DROPPED`）、`destination_anchor`、`reason`。
  - `skill_routing_cases`：`id`、`submission_id`、`kind`（`positive` | `hard_negative`）、`query`、`avoid_skill`、`expected_skill`。
  - `skill_market_telemetry` & `skill_retro_events`：按日聚合的 `preview_count` / `bundle_download_count`，以及结构化坑点记录（`skill_name`、`phenomenon`、`root_cause`、`countermeasure`、`recurrence_count`、`linked_submission_id`）。

### 3. 后端服务与 API 架构（模块化垂直能力）

- **Intake & Twin Detector Service**：
  - 支持解析 `.zip`（严格防 Zip-Slip、限制解压后 `<= 4MB`、自动剔除 `__MACOSX`/`.DS_Store`/二进制噪声）、解析单文件 Markdown、以及从 `assets/sanbao-alignment.json` 按队列批量创建待精炼单。
  - 调用共享 `bm25_search` 与正文 token Jaccard 计算 Top-5 相似存量技能；若 `Jaccard >= 0.40` 或同名桥接命中，默认高亮推荐 `merge_existing` 并阻止直接以新名字重复创建。
- **Security & Sovereignty Spector Engine**：
  - 将 `lute-skills-security-validator` 规则编码为纯确定性扫描器，覆盖 6 类检测器：
    1. 提示注入与指令劫持（`ignore previous instructions`、伪系统标签、零宽隐写字符 `U+200B..U+200F`、HTML 注释指令）。
    2. 宿主主权与品牌清零（`DSH`、`DeepSeek Harness`、`~/.dsh`、`dsh plugin add`、机器绝对路径 `/Users/<name>/`）。
    3. 私有上下文污染（可配置词表：如通用技能中未解耦的 `Momcozy`、`棉朵BloomBaby`、内部手机号/飞书私有链接）。
    4. 脚本与命令高危模式（`os.system`、`subprocess`、`eval`/`exec`、`curl | sh`、`rm -rf`、未声明外网请求）。
    5. 凭证与敏感路径读取（`~/.ssh`、`~/.aws`、`.env`、API Key 字面量）。
    6. Sanbao 安装硬上限（ID 63 字符正则、单文件 `<= 60,000` 字符、包文件 `<= 16`、UTF-8 字节一致性）。
- **Six-Dimension Quality Doctor & Normalizer**：
  - 统一六维静态评估算子（Schema 合规 20% + Frontmatter/CSO 触发质量 25% + 正文结构与祈使语态 25% + 方法论壁垒与错误处理 15% + I/O 契约完整度 10% + Sanbao 打包整洁度 5%），输出确定性 `0–100` 分与逐条可定位修复建议。
  - 提供零成本确定性一键规范化（补齐标准 frontmatter/README/manifest 骨架、替换历史宿主路径、自动提取章节至 `references/`、生成 Sanbao 自包含预览稿）；可选的 LLM 辅助润色（生成触发词变体与 `when_not_to_use`）必须经预算门禁确认。
- **What-If Routing Simulator**：
  - 在内存中克隆当前 81+ 正式目录并注入候选修订，重算全局 IDF，秒级返回：
    1. 候选自身正例 `hit@1` / `hit@3` 与负例误吸情况。
    2. 全仓既有 `eval/routing-bench.json` 用例的 `FIXED` / `REGRESS` 对比明细（任何 `REGRESS > 0` 直接标红阻断并列出被挤占的原技能与冲突词项）。
- **Dual-Mode Release & Canary Overlay Controller**：
  - 校验当前 `revision_id` 的 `bundle_sha256` 与六道门禁通过记录完全一致（防 TOCTOU 篡改）。
  - 本地可写模式：事务性落盘并调用统一构建管线更新全部索引与 `market_catalog.json`。
  - 云端只读模式：生成标准 Git 补丁包下载，并支持将审批通过的编译产物写入 `data/market_overlay/active.json`（含过期时间 `expires_at`），`/api/market/v1/skills.json` 读取时合并正式池与未过期 Canary 条目。

### 4. 前端工作台信息架构（与现有设计语言无缝融合）

不新建孤立微前端，直接在现有 Mineral-Sage / Titanium 设计系统下升级 `/lifecycle` 为四视图工作台，并与 `/market`、`/diagnostic` 互通：

1. **生命周期总览与收编队列（`/lifecycle` 主视图）**：
   - 顶部流水线漏斗卡：`待分诊收编` → `精炼改造中` → `门禁待放行` → `灰度/正式在架 (81+)` → `坑点回流待修` → `已归档`。
   - 右上角主操作按钮「**+ 导入外部 Skill**」打开多源收编抽屉（支持拖拽 `.zip`/`SKILL.md`、粘贴文本、从 `Sanbao 296 待物化队列` 批量勾选拉入）。
2. **单技能精炼工坊页（`/lifecycle/[submissionId]`）**：
   - 左侧固定进度栏：六道门禁实时灯号（`G1 同源分诊`、`G2 安全主权`、`G3 结构六维分`、`G4 规则核销`、`G5 路由碰撞`、`G6 分级验收`）与一键运行全部零成本检查按钮。
   - 中央五页签工作区：
     - **Tab 1 · 体检与分诊**：相似技能重叠对比卡、安全/结构问题逐行定位列表、一键确定性清洗按钮。
     - **Tab 2 · 编辑器与双栏 Diff**：`SKILL.md` 及附属 `references/*.md` 编辑、与外部原稿的逐行 Diff、版本切换器（`rev-1..N`）。
     - **Tab 3 · 原子规则核销台账**：自动从原稿提取定量数字/红线句，逐行点选 `MIGRATED` / `REWRITTEN` / `DROPPED` 并填理由。
     - **Tab 4 · 路由碰撞沙盒 & 分级评测**：正负向测试查询编辑器、一键运行 `81+1` 全库路由仿真、冲突词云解析、L1/L2/L3 评测面板（含预算上限锁）。
     - **Tab 5 · 专家归位与 Sanbao 发布**：选择 `a-market..h-enable` 场景与 `AGT-XXX` 数字员工、实时预览编译后 Sanbao `60K SKILL.md`、一键执行本地晋升或下载云端 Git Promotion Patch / 开启 Canary 灰度。
3. **回流与退役治理面板（`/lifecycle` 子页签 `坑点回流 & 退役`）**：
   - 展示 `/api/market/v1/*` 各技能拉取热度、登记实战坑点、一键从高频坑点生成重修单、以及退役前下游引用依赖检查器。

---

## Testing Decisions

- **好测试的唯一标准**：只验证外部可观测契约与端到端状态转换（输入外部包 → API 响应与门禁阻断/放行结果 → 最终生成的市场目录字节与 UI 可见状态），不耦合内部私有辅助函数签名。
- **最小化高层验证接缝（共复用并扩展 3 个现有 Seams，不另起炉灶）**：
  1. **契约与状态机门禁接缝（`src/backend/tests/` Pytest Seam）**：用内存/临时目录构造真实好包、带提示注入/`DSH` 泄漏的毒包、与存量撞车的双胞胎包、会导致路由回归的宽泛描述包，端到端断言 `POST /api/refinery/submissions` → 各门禁运行 → 未达标晋升必返 `409 Conflict`、全绿晋升产出的 `market_catalog` 100% 满足 Sanbao 契约，且 Alembic `upgrade head` 在空库与旧库上零错误。
  2. **全仓一致性门禁接缝（`python3 scripts/gate.py --full` Seam）**：将 Alembic 迁移校验、精炼安全扫描自测与 TypeScript/Next.js 生产构建纳入既有单命令门禁。
  3. **浏览器交互冒烟接缝（`src/frontend/e2e/` Playwright Seam）**：验证用户在 `/zh/lifecycle` 上传外部示例包 → 查看体检扣分 → 通过路由沙盒 → 预览 Sanbao 产物的主干用户旅程。
- **Prior Art**：沿用 `src/backend/tests/test_market_and_diagnostics.py`、`src/backend/tests/test_auth_middleware.py` 与 `src/frontend/e2e/home.spec.ts` 的无 Mock 真实端到端测试风格。

---

## Out of Scope

- 不在本期接入需要商业法律授权的外部电商/社媒爬虫接口（Amazon/Reddit/YouTube 正文抓取继续遵守 S2 `verified_no_go` 边界）。
- 不将工作台改造为面向公网匿名陌生人的开放 UGC 自由上传社区；写操作（导入、修订、评测、晋升、灰度）一律受登录鉴权与角色保护，公开匿名访问仅限只读浏览与 Sanbao 市场拉取。
- 不在本期一次性手工重写完剩余全部 296 个 Sanbao 待物化技能内容；本期交付的是让这 296 个技能与外部自创技能高吞吐、零事故流转上线的**工业化工作台管道**（并在验收中用真实外部技能样本跑通示范批次）。
- 不修改 `zjgulai/Sanbao` 桌面客户端代码；市场侧严格适配 Sanbao 既有 `ADR-0517` / `ADR-0532` / `ADR-0533` 协议。

---

## Further Notes

- **安全与成本双保险**：所有零成本门禁（G1 去重、G2 安全、G3 结构六维、G5 词法路由沙盒、Sanbao 编译预检）均可在 `< 1s` 内纯本地 CPU 完成；任何涉及 LLM 的辅助生成或 L2 评测必须由用户显式填入预算上限（默认 `<= 0.50 USD`）并手动触发。
- **单一事实源纪律**：云端 Canary Overlay 仅作为只读容器向 Git 提交过渡的受控缓冲层（默认 TTL 72 小时），正式基线永远以合入 Git 主仓并通过 `scripts/gate.py --full` 的产物为准。
