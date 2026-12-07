---
title: ADR-0005 Sanbao 生态百倍价值跃迁：高净值批量供给、xpert L2 考场与双向装配飞轮
doc_type: architecture
module: lifecycle
topic: sanbao-ecosystem-scale-flywheel
status: stable
created: 2026-12-07
updated: 2026-12-07
owner: self
source: human+ai
---

# ADR-0005: Sanbao 生态百倍价值跃迁：高净值批量供给、xpert L2 考场与双向装配飞轮

## Problem

精炼工作台（`ADR-0004`）与 Sanbao Market V1 分发管道（`generic-skill-catalog-v1`）已经上线运行，但当前生态仍处于「管道已通、货架偏薄、考场未接、双向反馈未闭环」的初级阶段，限制了平台对 `zjgulai/Sanbao` 产品的真实商业杠杆：

1. **高净值供给密度不足（81 vs 377+）**：`assets/sanbao-alignment.json` 中仍有 `92` 项 `governed`、`119` 项 `resolved` 与 `82` 项 `ambiguous` 外部技能未进入精炼流水线；本机 `~/.agents/skills` Tier A 有 `13` 个实战验证的自创项目技能尚未收编。结果导致 `53` 位 Sanbao 数字员工中仍有 `14` 位（含全部 `MGT-001..003` 与部分核心经营岗）在 `presets/preset-skills.json` 中 `installable_skills = 0`。
2. **766 个 xpert 标杆考卷处于沉睡状态**：`xpert-skills/` 包含 `766` 个带 `TASK + attachments + rubric + golden` 的 `evidence-pack`，却仅用于前端只读抽屉下载，未接入精炼工作台的 L2 任务评测，导致外部技能改版后缺少「无技能 vs 旧版 vs 新版」的自动化业务增益证明。
3. **Skill 与 Sanbao 宿主能力（专家 / MCP 连接器 / 版本升级）断层**：当前 `/api/market/v1/skills.json` 仅分发扁平技能条目，未声明 `required_connectors`（如 `ali1688`、`amazon-sp-api`、`feishu`），也不支持按数字员工（`AGT-XXX`）一键打包装配或客户端版本热更新检查。
4. **S5 运行时强契约覆盖率偏低（4/81）**：正式区 `72` 个带脚本入口的技能中，仅 `4` 个 VOC 候选具备 `typed` I/O Schema 与显式 `runtime` 权限策略；其余 `68` 个仍处于 `default_fail_closed` 状态，无法安全开放给 Sanbao 自治执行。

## Decision

确立下一阶段以「**供给规模化 × 考场自动化 × 装配生态化 × 契约安全化**」为核心的四维飞轮架构，不动摇既有 Git 权威源与只读容器安全边界：

1. **批量精炼流水线（Batch Refinery Pipeline，零 LLM 主导）**：
   - 将精炼工作台的单体导入扩展为可断点续跑的**批量精炼引擎**：优先批处理 `governed(92) + resolved(119) + Tier A(13)`，自动运行 G1（去重）→ 确定性清洗 → G2（安全主权）→ G3（六维医生）→ G5（`N+1` 增量路由防撞），将全绿候选一键推入待人工抽检/晋升队列，目标把可安装正式技能从 `81` 扩充至 `250+` 并清零 `14` 位数字员工的「零技能空窗」。
   - 对剩余 `82` 项 `ambiguous` 多版本候选，采用「六维医生评分 + 规则密度 + 文件完整度」自动排序择优，大幅压缩人工裁决时间。

2. **xpert 766 考卷驱动的 L2 自动化考场（Evidence-Pack Eval Harness）**：
   - 建立 `s2/s3 -> evidence-pack` 考卷自动组卷器，为每个业务场景家族绑定 `3–5` 道紧凑型 `xpert` 考卷（含至少 1 道跨场景 hard-negative）。
   - 采用**单维拆分轻量判者 + 预注册 USD/Token 硬熔断锁 + 结果指纹缓存**（同 `skill_sha256 + rubric_sha256 + model` 绝不重复花钱重跑），在精炼工作台输出可审计的三臂业务增益读数，彻底根除历史重试超支风险。

3. **Sanbao 双向装配与热更新协议（Market V2+ Extensions）**：
   - 扩展 `market_catalog.json` 与 `/api/market/v1/skills.json` 契约字段：`required_connectors`、`recommended_experts`、`changelog`、`min_sanbao_version` 与 `update_manifest_url`。
   - 新增按专家一键装配端点 `GET /api/market/v1/experts/{expert_id}/bundle.json` 与批量更新比对端点 `POST /api/market/v1/check-updates`，让 Sanbao 客户端一键武装数字员工并在缺失 MCP 时给出前置引导。

4. **S5 强契约与可观测性全覆盖（4/81 → 100% 脚本型技能）**：
   - 为其余有 `core.py`/`run.py` 入口的正式技能批量生成并校准 `input_schema`/`output_schema` 与显式 `runtime` 权限策略（`allowed_tools`/`risk_level`/`side_effects`/`approval_required`/`network_access`），使 `SkillRunner` 与 Sanbao 执行器全面进入确定性强门禁时代。

追踪：Spec #31（`docs/product/sanbao-ecosystem-scale-and-eval-flywheel-v1.md`）；Tickets #32–#37（`docs/plans/sanbao-ecosystem-scale-tickets.md`）。

## Alternatives considered

- **继续逐个手工在 Web UI 点击导入 296 个技能**：否决。逐条手工操作耗时数周，且容易在跨技能命名与路由边界上出现前后不一致；应以「批处理引擎跑通确定性门禁 + Web 工作台集中裁决例外与晋升」实现 100x 效率提升。
- **直接让通用 LLM 重写全部 300+ 外部技能**：否决。盲目全量 LLM 重写不仅成本高昂，还极易丢失私有领域规则（Rule Drift）并产生同质化幻觉；坚持「确定性清洗 + xpert 考卷驱动按需精炼」路线。
- **绕过 S5 `runtime` 策略直接在 Sanbao 放开全部脚本执行**：否决。无显式权限与契约的脚本直接执行违背最小权限红线，必须先完成 `typed` 契约与 `risk_level` 分类再放行执行。

## Consequences

- **正面**：正式可安装技能供给从 `81` 跃升至 `250+`，`53` 位数字员工全部武装可用技能；`766` 个高价值 xpert 考卷从静态存档转化为持续证明业务价值的自动化考场；Sanbao 客户端获得专家套装装配、MCP 依赖提示与版本热更新能力。
- **代价**：全库路由基准 `eval/routing-bench.json` 将随技能扩容至 `1,200+` 条用例，需保证共享 `bm25_search` 索引与增量门禁耗时控制在秒级。
- **边界**：外部平台爬虫授权（Amazon/Reddit/YouTube）继续严格遵守既有 S2 `verified_no_go` 法律与合规边界，不纳入自动化采集范围。
