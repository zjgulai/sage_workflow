---
title: Sage Workflow 待完成任务盘点
doc_type: review
module: repository-governance
topic: pending-inventory
status: superseded
created: 2026-12-10
updated: 2026-12-14
owner: self
source: ai
---

> **取代注记（2026-12-14）**：本文件 §P0–§P3 的开放任务部分已由 `docs/reviews/capability-map-and-backlog-20261214.md`（能力图谱与待办总账）取代；其 12-11 批次执行闭环记录仍有效，作为历史证据保留。新目标与票单见 `docs/plans/sanbao-delivery-v2-tickets.md`（T8–T11）。

# Sage Workflow 待完成任务盘点 — 2026-12-10

## 盘点口径

本文件是当前待办盘点，不是完整周复盘。证据来源：仓内 roadmap/评估文档、GitHub issue 列表、Git 状态、SQLite 只读检查、生产站只读 API、以及本地完整门禁实跑。

已实跑验证：

- `python3 scripts/gate.py --full`：PASS，25/25。
- `python3 layout/scripts/evaluate_skill_graph_scales.py`：S0 `meets_local_gate`；S1/S3/S5 `partial`；S2/S4 `blocked`；S6 `not_evaluated`。
- `python3 layout/scripts/validate_voc_execution_review.py`：`awaiting_authorization`；reviewed real input 1/4；paired arms 0/2。
- Git：`main...origin/main` 无 ahead/behind；无 tracked modification；存在未跟踪运行态文件。
- 生产站 `https://workflow.sagegogo.com`：`/api/health` 返回 `skills_count=81`，`/api/market/v1/skills.json` 返回 `total=81`；本地对应计数为 249。

## P0 — 当前最优先

### 1. 发布滞后：生产仍是 81 skills，本地已是 249 skills

- 本地 `src/backend/app/data/market_catalog.json`：249 个 market skills。
- 本地 `org_taxonomy.json`：`lute_skills=249`。
- 生产 `workflow.sagegogo.com`：仍是 81。
- 结论：S2 批量物化、S3 路由、S4 xpert 考场、S5/V2+ 协议与 S6 强契约浪潮尚未完整发布到生产。
- 下一步：按 `docs/deploy/workflow-sagegogo.md` 更新发布，部署后执行该文件的验收清单，并补记 evidence。

### 2. Issue 与文档状态需要收口

- GitHub `#18`–`#22` 仍为 OPEN，但仓内已有 `build_org_taxonomy.py`、`GET /api/taxonomy`、组织视图和 M1/M2/M3 映射产物；`docs/product/org-taxonomy-catalog-v1.md` 也标注第二步、第三步已完成。需要复核验收后关闭或改写剩余范围。
- GitHub `#31` 仍为 OPEN，但 `#32`–`#37` 均已 CLOSED。需要判断父 Spec 是否随发布收口关闭，还是保留为生产发布/后续验证 tracker。
- `README.md`、`CLAUDE.md`、`docs/product/org-taxonomy-catalog-v1.md` 等仍大量沿用 81 skills 口径；本地实际为 249。需要做一次状态文档同步，避免旧口径继续误导。

### 3. 工作树运行态残留需要分类，不可直接删除

当前未跟踪项：

- `data/refinery/`：56 个 revision/source snapshot 目录，约 3.0 MB 总量的一部分。
- `data/lute_starlink.db-shm`、`data/lute_starlink.db-wal`：SQLite 运行态文件。
- `scope_fix1.json`、`scope_fix2.json` 及对应空 `.err`：根目录一次性输出，属于根目录污染。
- SQLite 当前表内 `skill_submissions=0`、`skill_revisions=0`，但文件系统存在 refinery artifacts；两者需要 reconciliation，不能假设这些 artifacts 仍代表活跃任务。

下一步：先备份/归类，再决定更新 `.gitignore`、迁入 `tmp/`、归档，或确认后清理。不要未确认直接删除。

## P1 — 阻塞真实 Agent 能力的人工门禁

权威来源：`docs/architecture/skill-graph-s0-s6-assessment.md` 与 `validate_voc_execution_review.py` 当前输出。

### S2 Execution Quality：blocked

当前硬阻塞按依赖顺序排列：

1. 仅本地确认 YouTube 申请组织法定名称；该动作不授权外部提交。
2. 补齐业务 owner、法务/隐私 reviewer、采购 owner、技术 owner。
3. 复核官方提交入口与接收团队。
4. 取得正式业务、法务/隐私、采购批准。
5. 单独取得“允许对外提交”的明确授权。
6. 取得平台书面许可或满足合同、用途、凭证、配额、保留/删除控制的官方 API route。
7. 审批 10 条小样本协议：选择规则、去标识化、去重、限速、失败停止、人工复核与 provenance。
8. 为其余 3 个 VOC Pilot Skill 导入 reviewed、deidentified real input：`cbec-customer-voice-analyzer`、`da-social-sentiment-tracker`、`da-voc-sentiment-analyzer`。
9. 业务方批准共同任务/no-Skill prompt、各 rubric `pass_rule` 与 aggregate decision rule。
10. 明确批准 Provider、model、endpoint class、最多调用数、总 token 预算、数据范围与授权有效期。
11. 执行 no-Skill 与 single-Skill paired arms。
12. 完成隐藏 arm 身份的业务盲评，并记录最终 gate decision。

当前事实：YouTube/Reddit/电商三份 packet 只是 `content_only_no_submission`；可执行 route 仍为 0；未授权正文采样、connector、凭证或外部提交。

## P2 — 治理与工程质量任务

### S0/S4 Graph membership 与 Composition

- 当前 catalog/registry/graph 均为 249 skills，但 `CATALOG_UNASSIGNED` 已扩到 175 个。S0 本地完整性仍过门禁，因为未知项被隔离；这不等于语义归图完成。
- 必须人工确认 `voc-single-post-intelligence-mining` 的 graph membership。
- 必须人工判断四个 VOC Candidate 是互斥路由、并行分析还是顺序 handoff。
- 如需组合，新增可追溯的 `voc-comment-analysis` route，定义 typed handoff artifact，并测试缺节点、上游失败、部分成功、重复工作和合并冲突。
- 与“单 Agent + 动态 Skill”基线比较；无实测增益则不拆多 Agent。

### S1 Trigger & Search

- 当前 reviewed real case 只有 1 个；raw lexical Recall@5=0.00，context policy Recall@5=1.00、Precision@5=0.20。
- 每个 Candidate 至少导入真实正例、明确反例、近邻歧义例；内容必须脱敏。
- `agent_workflow` case 必须人工标注 ordered `expected_route`。
- 业务方确认误触发成本、acceptable top-k 与阈值。
- 根据失败 case 修订 positive/negative triggers，重新生成 Registry 后回归。
- 搜索实现需记录 candidate score、拒绝原因和最终选择，不能只返回命中结果。

### S5 Runtime Governance

- 四个 VOC pilot 的 policy declaration 已完整，`SkillRunner` 已成为 Registry execution enforcer，后端已有负向授权测试。
- 仍需收口 partial 状态：验证授权裁剪是否在 discovery 前发生、 enforcement 是否覆盖 import/dispatch 全路径、文件写入/network/provider call/真实发送是否有逐类审批规则、以及负向测试是否覆盖未知 Skill、越权 tool、网络拒绝、版本漂移、审批缺失。

### S3 Efficiency

- 目前只有 `duration_ms`、`latency_ms`、`tokens_used` 基础字段；没有聚合效率证据。
- 增加 trace ID、Skill version、candidate count、loaded Skill count/context tokens。
- 记录 p50/p95、tokens、cost/success、cache hit、retry、人工接管。
- 固定模型、样本、版本后比较 direct-load 与 retrieve-then-load；质量低于 S2 门禁时，成本下降不算达标。

### S6 Business Reuse

- 当前 `not_evaluated`，没有可归因业务结果数据。
- 选择一个 workflow owner 和一个业务窗口。
- 记录 baseline：人工时长、审核时长、返工率、吞吐量。
- 记录 pilot：周期、质量、人工接管、失败原因。
- 统计复用率与 failure-to-eval conversion rate；仅在 shadow/canary 证据通过后讨论 Activated。

## P2 — Skill 评测与孵化任务

### 两张 crisis checklist 仍未达到晋升条件

`under_review_skill/crisis-statement-approval-checklist` 与 `under_review_skill/opinion-impact-level-checklist`：

- 静态内容分均为 91/100，结构 validator pass。
- Promotion decision 均为 `not promoted`。
- `examples/evals.json` 尚未执行。
- v2 场景三臂均为 9/9，属于 ceiling case；独立收益未证明。
- 当前题目族覆盖不足。
- 静态评分不能构成行为质量证据。

### xpert task-eval 管线后续修复

来自 `eval/reports/2026-12-06-public-opinion-crisis-task-pilot.md` 的未闭环建议：

1. 修评测资产：建立 rubric/附件冲突清单并回写 cohort 风险注记。
2. runner 改为单臂完成即落盘，支持单臂重跑与断点恢复。
3. solver contract 加入输出长度约束和“必须显式报告的关键数值”字段。
4. 用顺序执行或 cache-busting 重跑 1 个 tid，校准真实成本。
5. 下一轮选择规则不完整嵌入附件的题目，或用隐藏规则包提高 skill 区分度。
6. 对 LLM judge 结果做 1 个 tid 人工抽检。

### Skill inventory 后续维护

`docs/reviews/skill-inventory-20261205.md` 已部分过时：`lute-llm-tech-research` 孵化残缺问题已随后续扩容改变，Tier A 也已有批量入库迹象。仍需：

- 复核 Tier B 条目，标注“自创→收编 / 自创→留原地 / 第三方→排除”。
- 扫描项目级 `.devin/skills/`、`.claude/skills/`。
- 对存量 skills 做内容级 eval 抽样，而不是只看结构完整。
- 复核完成后把盘点报告从 draft 转 stable 或生成新版本。

## P3 — 旧产品 backlog，需重新确认是否仍有效

以下任务来自 2026-06 文档，部分已被后续工作覆盖，不能直接按原文执行：

- 知识图谱节点编辑。
- SQLite → PostgreSQL 迁移。
- Skill 市场真实发布/安装管道的进一步增强。
- 定时任务与自动巡检。
- 多租户 RBAC。
- 外部 API 真实对接。
- 单元测试覆盖率目标。
- 移动端体验完善。

处理原则：先对照当前 249-skill/Sanbao Market V2+ 架构重新验收，再把仍有效项迁入当前 tracker；不要直接复活旧 Wave 计划。

## 建议下一批执行顺序

1. **先发布**：把本地已验证的 249-skill main 发布到 `workflow.sagegogo.com`，完成生产验收。
2. **再收口 tracker/docs**：关闭或重述 `#18`–`#22`、`#31`；同步 README/CLAUDE/spec 的 249 口径。
3. **清理工作树**：分类 `data/refinery`、SQLite wal/shm、`scope_fix*`；先备份，再决定是否忽略、归档或删除。
4. **拿人工裁决**：优先确认 YouTube 组织法定名称和 owner/reviewer 链；没有这项，S2 真实执行继续 blocked。
5. **补真实评测资产**：扩展 reviewed real cases、prompt/rubric/provider 审批与 paired arms。
6. **做 graph 语义归图**：先处理 `voc-single-post-intelligence-mining`，再分批处理 175 个 unassigned。
7. **恢复 checklist 验证**：设计能区分 candidate 收益的非 ceiling 题目，执行 `examples/evals.json`。

## 批次执行闭环（2026-12-11）

用户批准「建议下一批」后，本批次已完成：

1. ✅ **生产发布**：rsync + 重建发布至 workflow.sagegogo.com。验收：market total=249、taxonomy lute_skills=249、xpert 766、关键页面 200、27 个容器无异常。同期发现并修复 health `skills_count` 分页截断 bug（`list_skills` 默认 page_size=100，改用 `count_skills()`）。
2. ✅ **tracker 收口**：#18–#22 逐票核验生产证据后关闭；#31 父 Spec 在 V2+ 协议字段（eval_badge 249/249、专家套装与 check-updates 端点存活）验证后关闭。**open issues 清零**。
3. ✅ **文档同步**：CLAUDE.md/README/runbook 更新为 249 口径；org-taxonomy spec 加规模注记；ADR/PRD 历史快照未改写。
4. ✅ **工作树卫生**：.gitignore 补齐 db-shm/db-wal/refinery/market_overlay/market_installs；scope_fix* 移入 tmp/outputs/；工作树不再有未跟踪噪声。data/refinery 56 个目录为孤立运行产物（DB 无对应记录），已正确忽略，删除与否留待用户决定。
5. ✅ **voc-single-post 归图**：证据链（SKILL.md 互斥分工声明 + master index related_skills 全指向 CBEC_CROSS_BORDER 成员 + 同域数据洞察）支持归位 CBEC_CROSS_BORDER，登记代号 DSP，unassigned 175→174。未添加任何依赖边（边/组合不得语义推断，待人工裁决）。gate 25/25 PASS。
6. ⏸ **174 个 unassigned 分批归图**：仍需逐批人工语义裁决，本批次未展开。

仍未完成（人工门禁）：

- YouTube 组织法定名称、owner/reviewer 链、正式审批与对外提交授权——已在会话中向用户提出裁决包。
- VOC 真实样本、prompt/rubric/provider 审批、paired arms 与盲评。
- checklist 非 ceiling 题目设计与 evals.json 执行——本地 Claude CLI runner 模式已存在（xpert 三臂），需适配 evals.json 格式。

## 未检查 / 未执行

- 未 SSH 到生产主机检查容器、镜像 digest 或部署目录。
- 未修改代码、文档、issue 状态、`.gitignore` 或生产环境。
- 未删除任何运行态文件。
- 未进行完整周复盘要求的跨会话 transcript mining；本文件只覆盖当前仓内与线上可读证据。
- 未执行任何外部提交、平台申请、正文采样、provider 调用或生产 mutation。
