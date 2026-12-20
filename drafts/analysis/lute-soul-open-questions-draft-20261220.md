---
title: 回问 soul 仓三项未裁口径（METHOD 证据态 / GATE-ADM-7D 双正文 / workbench-tool_service 归口）
doc_type: analysis
module: workflow
topic: soul-open-questions
status: draft
created: 2026-12-20
updated: 2026-12-20
owner: self
source: ai
---

# 回问 soul 仓三项未裁口径

> 依据 `lute-workflow-capability-input-backend-adaptation-draft-20261220.md` D-P5 裁定（2026-12-20 已拍板：本仓一律按未裁显式标注，不得自选）。
> 本件为对外回问稿，发送前由用户复核；对端 = Sage-Native-soul 维护者。

## Q1 证据态 `METHOD` 归位

- 事实：soul 审计定义六级证据态，但 108 行矩阵中 `METHOD` 使用 0 次；`sage_workflow` 供给主体是 259 份方法资产（SKILL.md 方法论 + 部分强契约脚本）。
- 影响：外源方法资产映射到 108 能力时只能在 `DESIGN / METHOD / GAP` 三选一，选错直接改变 P0/P1/P2 台账读法。
- 本仓临时口径：未裁前一律 `M1|explicit_gap`，不申报 METHOD 命中。
- 请裁：METHOD 的进入判据与适用范围（是否仅限"无 executable 的方法资产"？）。

## Q2 `GATE-ADM-7D` 双正文

- 事实：七维名在 `SOUL/CONTEXT.md` 与六类标准 §1.2 不一致（差异含：依赖闭包披露 / 离线盲测 / 退出策略 vs 独立验收签认 / 租户授权）；soul 分批规划稿拟以 `CONTEXT.md` + M09 为真源但**未获批**。
- 影响：本仓映射件、签认台账、consumer test 断言都要引用七维名，两套并行=每个引用点都是未来返工点。
- 本仓临时口径：草稿一律采 `CONTEXT.md` 版并逐处标注「待 soul 裁决」；差异项两套并列记录。
- 请裁：哪份为真源、是否按"一条事实只有一个家"收敛另一份为引用。

## Q3 `workbench`(E90) vs `tool_service`(E94) 归口歧义

- 事实：soul 分批规划稿对 voc-workbench 同段既写「资产类型 workbench、桌面归口『专家』」，又写「按 tool_service/MCP 描述符登记 M09」；`AssetKind` 中两者互斥。该段为 soul 工作树未提交内容（HEAD 尚无），存在时序风险。
- 影响：决定同类只读交付物进「专家」桶还是「扩展」桶，进而决定 AccessPlan `sanbao_bucket` 与席位绑定路径。
- 本仓处置：本仓 3 个只读适配器（amazon/reddit/youtube）一律按 `tool_service`(E94) 登记，不借 M09 之名写 workbench；将来内部精炼台若对外，另案回问，不沿用本答复。
- 请裁：voc-workbench 的 AssetKind 定值；以及"M09 扩展中心登记位置"与 AssetKind 枚举的关系是否解耦。

## 请一并知悉（非提问）

- 本仓已按 D-68 落第 4 份 consumer 镜像 `contracts-pin.json`（18 件，`soul_commit=2dd55ce6`，`check_soul_contracts_pin.py` 无条件进 gate；漂移即 FAIL、缺 soul 目录显式 SKIP）。
- 本仓对外措辞已全部启动降级为「候选供给层 · 自测级 · 上限 M2」（WP-03 进行中）；身份诉求见 `lute-identity-proposal-capability-backend-draft-20261220.md`。
