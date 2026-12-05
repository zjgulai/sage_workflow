---
title: Skill 全生命周期盘点报告（仓内 + 外部两层）
doc_type: review
module: skill-lifecycle
topic: skill-inventory
status: draft
created: 2026-12-05
updated: 2026-12-05
owner: self
source: human+ai
---

# Skill 全生命周期盘点报告 — 2026-12-05

> 配套规范：`docs/workflows/skill-lifecycle-workflow.md` §4/§6。本文档是盘点**基线快照**，分类为脚本初筛 + 人工复核队列，非最终裁决。

## 0. 口径与方法

- **扫描根**：仓内 `skills/`、`under_review_skill/`、`core_skills_library/`；外部 `~/.claude/skills`、`~/.agents/skills`、`~/.config/devin/skills`、`~/.codex/skills`、`~/.copilot/skills`。
- **去重**：按 SKILL.md `name` 字段跨根去重（同一 skill 常镜像安装到多根）。目录项合计约 1100，**唯一 skill 名 343 个**。
- **自创判定**（满足任一即候选，见 workflow §4.2 与 skill-forge `references/intake-grading.md`）：中文业务场景 description / 引用自有项目（xpert、sage、mkt53、superset、dws、getnote、lark、voc 等）/ 配套 retro 或数据产物。
- **局限**：项目级 `.devin/skills/`、`.claude/skills/`（各仓内）未纳入本次扫描，列为后续批次；第三方 skill 未逐个人工甄别，Tier C 为兜底分类。

## 1. 仓内层（存量治理）

| 层 | 目录数 | SKILL.md | 说明 |
|---|---|---|---|
| `skills/` | 82 | 81 | `_shared/` 为共享模块非 skill；81 个正式 skill **全部**具备 README/.skill-meta/references/tests/scripts/examples 六件套，结构高度统一 |
| `under_review_skill/` | 4 | 3 | `lute-skills-security-validator`、`xpert-wave-runner`（本次迁入）、`skill-forge`（本次新建）；**异常：`lute-llm-tech-research/` 仅含 `test/` 目录、无 SKILL.md**，孵化条目不完整，需补档或清退 |
| `core_skills_library/` | 4 | 0 | `under_opt_skills/`、`市场调研与分析库/`、`算法模型库/` 等策略笔记库，按 repo-layout 定位非路由 skill，不盘点 |

**仓内结论**：结构层健康度高（零缺件）；唯一治理问题是 `lute-llm-tech-research` 孵化残缺。81 个存量 skill 的**内容级**健康度（eval 报告时效、description 触发质量、complexity 与实际长度匹配）未在本次扫描范围，建议作为下一批盘点（可用 `lute-skills-eval` 抽样跑分）。

## 2. 外部层（收编候选队列）

### 2.1 总量

- 唯一 skill 名：**343**；跨根分布：5 根 13 个、4 根 88 个、3 根 207 个、2 根 28 个、仅 1 根 7 个。
- `~/.agents/skills`（130 个）为规范源目录，`.config/devin/skills`（21 个，20 个为符号链接）、`.claude`/`.codex`/`.copilot` 多为镜像安装。
- CJK description 的唯一 skill 约 **80 个**——自创候选的上界。

### 2.2 Tier A — 高置信自创（项目绑定，优先收编评估）

| skill | 绑定项目 | 当前位置 | 收编建议 |
|---|---|---|---|
| `mkt53-week-retro` | mkt53 | .agents/.claude/.codex/.copilot | 评估迁入 under_review |
| `mkt53-static-deploy-verify` | mkt53 | .claude/.codex/.copilot | 同上 |
| `superset-ops` | Superset 生产运维 | .agents/.claude/.codex/.copilot | 同上（含生产红线，注意脱敏） |
| `superset-chart-rebuild` | Superset 看板重建 | .agents/.claude/.codex/.copilot | 同上 |
| `voc-labeling-api-sop` | VOC 标注 | .agents/.claude/.codex/.copilot | 同上 |
| `voc-nlp-enrichment` | VOC NLP | .agents/.claude/.codex/.copilot/.config/devin | 同上 |
| `patrol-incremental-repo-drift` | Sage | .agents/.claude/.codex/.copilot/.config/devin | 同上 |
| `generate-daily-project-report` | 日报→飞书 | .claude/.agents/.codex/.copilot/.config/devin | 同上 |
| `dws` | 钉钉产品能力封装 | .agents/.claude/.codex/.copilot | 同上 |
| `ecommerce-return-analysis` | 跨境电商退货分析 | .agents/.claude/.codex/.copilot | 同上 |
| `week-retro-loop` | 周复盘工作流 | .agents/.claude | 同上 |
| `ste` | ASD-STE100 汇报规范 | .agents/.claude | 规则型，评估是否值得 skill 化 |
| `xpert-wave-runner` | xpert | lute `under_review_skill/`（已迁入） | 孵化中，见其 README 晋升条件 |

### 2.3 Tier B — 疑似自创，需人工复核

`ai-fluency-index`、`codex-self-evolution`、`kaee-autoresearch`、`obsidian-gbrain-vault-governance`、`obsidian-graph-diagnose`、`obsidian-graph-optimize`、`container-script-deploy`、`case-to-listing-kit`、`bozo-writer`、`ai-drama-prompt-factory`、`promptforge-content-release`、`skill-sync-to-external-repo`、`caveman-commit`/`caveman-compress`/`caveman-review`、`context-engineering`、`human-ai-collaboration-dev`、`dev-workflow`、`project-orchestrator`、`grill-me`/`grilling`/`grill-with-docs`、`ultraqa`/`ultrawork`、`pua`、`ralph-loop`、`swarm-orchestration`、`team`、`sciomc`、`manage-taskboard`、`nmem-space-bootstrap`、`planning-with-files`、`aihot`、`anysearch`、`deep-interview`/`deep-research`/`autoresearch`/`external-context`/`consolidate-memory`/`example-skill`/`agent-development`/`command-development`/`hook-development`/`mcp-integration`/`skill-development`/`writing-rules`、`getnote-*`（6 个，可能为 Get笔记产品自带）、`lark-*`（6 个，可能为 lark-cli 官方）、`Feishu-CLI-Setup`、`omc-*`/`paseo-*`/`wigolo-*`/`gitnexus-*`/`huashu-design`/`impeccable`/`archify`/`drafter`/`blueprinter`/`excalidraw-diagram-generator` 等。

> 复核要点：Tier B 中混有「用户自建的中文业务 skill」「第三方插件/产品自带 skill」「从其他 AI 工具迁移的 skill」三类。判定时优先看：description 是否中文业务场景、是否引用自有项目、git/来源记录。`getnote-*`、`lark-*`、`Feishu-CLI-Setup` 大概率为产品官方件，不建议收编；`omc-*`、`paseo-*`、`wigolo-*`、`gitnexus-*` 为第三方套件，不收编。

### 2.4 Tier C — 第三方/产品自带（不盘点）

其余约 220 个唯一 skill：OpenAI/Codex 插件系（agent-development、hook-development、skill-development、migrate-to-codex、using-superpowers 等）、图像/视频生成系（seedance-*、kling-*、nano-banana-*、gpt-image-2、comfyui-*、recraft-* 等）、设计工程系（impeccable、frontend-design、design-taste-frontend、huashu-design、ui-designer、theme-factory 等）、文档处理系（docx、pdf、playwright、figma-*、obsidian-* 通用件）、框架最佳实践系（react-nextjs-patterns、vue-best-practices、supabase-postgres-best-practices、mysql-patterns、godot-*、energyplus-*、rust-desktop-applications、linpingzhi 等）、科研/深度研究系（deep-research、sciomc、autoresearch、graphify、understand-*）。

## 3. 收编队列（建议优先级）

| 序 | 动作 | 对象 | 依据 |
|---|---|---|---|
| 1 | 修复孵化残缺 | `under_review_skill/lute-llm-tech-research` | 无 SKILL.md，阻塞晋升门禁统计 |
| 2 | Tier A 逐个过立项判定 | 13 个项目绑定 skill | 已有真实使用记录，符合「先实践后蒸馏」路径 A |
| 3 | Tier B 人工复核分诊 | ~40 个 | 产出最终自创清单，更新本文档 |
| 4 | 项目级 skill 扫描 | 各仓 `.devin/skills/`、`.claude/skills/` | xpert-wave-runner 已示范迁移路径 |
| 5 | 存量 eval 抽样 | `skills/` 81 个 | 用 `lute-skills-eval` 抽 10-15 个跑分，建立质量基线 |

## 4. 待办与维护

- 本报告为 `status: draft`：Tier B 复核完成后转 `stable` 并回写 `skill-forge` 盘点判定口径的实战校准。
- 复核完成标准：每个 Tier B 条目标注「自创→收编 / 自创→留原地 / 第三方→排除」三态之一。
- 下次全量盘点建议随季度 retro（`docs/reviews/lute-week-retro-*.md`）节奏执行。
