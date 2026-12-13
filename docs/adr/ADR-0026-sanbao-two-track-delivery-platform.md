---
title: ADR-0026 Sanbao 输送平台双轨策略：工作流降维送达 + 客户端协议演进
doc_type: architecture
module: lifecycle
topic: sanbao-two-track-delivery-platform
status: stable
created: 2026-12-14
updated: 2026-12-14
owner: self
source: human+ai
---

# ADR-0026: Sanbao 输送平台双轨策略：工作流降维送达 + 客户端协议演进

> 编号说明：本仓原 ADR 序列止于 ADR-0005；历史工作副本 `QoderWork/sage_workflow` 的 ADR 序列止于 ADR-0025（回收对账见 `docs/reviews/capability-map-and-backlog-20261214.md` §5）。为避免双副本撞号，自本文件起两条线合并为**全局续号**，回收进来的文档保留原编号并携带 `provenance` 注记。

## Problem

sage_workflow 要让 Sanbao Sage 产品获得「工作流」与「专家 skill」的**完美输送**。2026-12-14 实测表明，单 skill 维度的输送链已经真实存在（生产 feed `total=251`、`adapter=generic-skill-catalog-v1`、编译器进 gate），但更高维度的输送被三重断裂卡死：

1. **载荷维度**：Sanbao 远程安装路径（对端 `ADR-0532` 两阶段 preview）`skillFiles` 恒为**单文件 SKILL.md**（256KB fetch 上限、SSRF 红线、5min 缓存）。本站产出的 `bundle.zip` 有产无消，72 个 canonical `core.py`/`run.py` 入口经远程 feed 实际不落地；客户端明示无代码执行权限。
2. **语义维度**：「工作流 / preset / 专家」在对端已无活动表达——Tier E（2026-11-14）删除岗位 Preset 体系与技能 importer；53 席专家是构建期生成物且 `design_only / productionAuthorized=false / 已安装技能 0`。本站自造的 `/v1/presets.json`、`/v1/experts/{id}/bundle.json`、`POST /v1/check-updates`、`POST /v1/install/{id}` 四个端点对端**零引用**。
3. **证据维度**：不存在任何一台真实 Sage 实例把本站添加为自定义源的读数。按本仓「证据等级如实标注」纪律，输送平台叙事目前只到「供给侧管道就绪」级，未到「送达」级。

## Decision

确立**双轨并行**策略，两轨互不阻塞：

**Track A（降维送达，本仓内闭环，本期交付）**

1. 将 `presets/workflows.json` 的 8 个场景家族编译为 8 个「工作流编排说明书」skill（`skills/workflow-*`，`skill_type: workflow-orchestration`），进入正式 catalog（251→259）随既有 feed 通道送达。编排 skill 只含 persona、成员技能清单（按技能名引用）、推进顺序与交接条件，不内联成员正文（守 60K 上限，单篇目标 <8K）。
2. 事实源唯一：`presets/workflows.json` 为 SoT，编排 SKILL.md 为**生成物**（与 Registry 同纪律：禁手改、`--check` 进 gate）。
3. feed 条目**向后兼容预留**可选字段 `kind`（`skill|workflow`）、`presetUrl`、`expertBundleUrl`——对端归一化忽略未知字段，不破坏 `generic-skill-catalog-v1` 契约；字段被消费与否待真机验收确认。
4. 本期 DoD = **真机送达**（一台 Sage 0.2.6 添加本站源，完成搜索→预览→安装→`watch` 热发现，证据落仓）+ **语义送达**（工作流以可辨识的编排单元出现在客户端）。
5. 专家全集（53 席 persona skill）**本期不送**：其一是 `presets/experts/` 含大量 pending_supply 空壳；其二人设经远程通道只会退化成单文件提示词。persona 语义先随 8 条编排 skill 携带，完整专家装配留给 Track B。

**Track B（协议演进，RFC 先行，对端窗口后 PR）**

6. 在本仓撰写 `sanbao-preset-catalog-v1` 协议 RFC（新 adapter kind：专家套装 + 工作流结构 + 更新清单三合一），作为对端 ADR/PR 的弹药；**本期不向 Sanbao 仓提 PR**（对端刚完成 Tier E 清理，强推新 adapter 被门禁打回概率高）。
7. 建立对端契约快照：将 Sanbao 的 `skill-map.json`/`role-assignments.json` 摘要与 commit sha 固定进本仓（`sources/sanbao/` 扩展），把 78 条 `LUTE_TO_SANBAO_BRIDGE` 别名从「口头引用」升级为「快照校验」。
8. 遥测降级方案：对端不调用本站回执端点期间，以 `workflow.sagegogo.com` Nginx 访问日志中 `/api/market/v1/*` 的 UA/IP/条目命中作为送达量的代理读数，写入 review 惯例。

## Alternatives considered

- **强推 bundle.zip 多文件载荷**：否。对端远程路径硬编码单文件且有「无代码执行」权限叙事，推载荷格式等于要求对端重开 ADR-0517 本体裁定，周期不可控。
- **只等对端协议落地再输送**：否。零送达证据下「平台」叙事不成立，且对端 `design_only` 状态说明其自身也未通电，等待不产生进度。
- **53 席专家全量转 persona skill 上架（251→304）**：否。约 1/3 席位挂载为空壳（ADR-0005 自认 14 席零技能），上架即污染「Sage 官方精选」信任位；降维 persona 也已在编排 skill 中部分覆盖。
- **把 graph routes（17 行 / 4 route）直接导出为工作流**：否。route 全部隶属 CBEC 单图、无组合语义认证（S4 = blocked），导出的只是投影骨架不是可执行流程；工作流语义继续走 S0–S6 治理链渐进归图，与输送解耦。

## Consequences

- **正面**：工作流维度两周内可拿到真机送达证据；feed 结构不变、对端零改动即可消费；Track B 有完整 RFC 与契约快照，对端开窗时可即时提 PR。
- **代价**：`skills/` 出现一类新形态「生成型编排 skill」，需在 `docs/repo-layout.md` 与 Universal Skill Schema 注册其纪律；catalog 计数、路由基准分母、market 断言（`total=249→251→259`）需要同批更新；`route-bench-lexical-gate 0.94` 有回归风险，必须为 8 条编排 skill 配负向触发用例。
- **边界**：不修改对端仓库；不放开远程脚本执行承诺；`presets/experts/AGT-*.md` 与 `assembly-index.json` 继续作为本站工作台内部装配投影，不是对端合同；VOC 授权链与 176 节点归图不在本 ADR 关键路径。

追踪：Spec #38（`docs/product/sanbao-delivery-platform-v2.md`）· Tickets #39–#42（`docs/plans/sanbao-delivery-v2-tickets.md`）。
