---
title: sage_workflow 能力输入后台身份与晋升条件提案（供 soul 裁定）
doc_type: analysis
module: workflow
topic: identity-proposal
status: draft
created: 2026-12-20
updated: 2026-12-20
owner: self
source: ai
---

# sage_workflow 能力输入后台身份与晋升条件提案

> 提案对象：Sage-Native-soul（唯一语义权威，D-66/D-68）。本件不构成任何确权自我声明；编号不代 soul 分配（GATE_3 拦截 ≥87）。
> 背景裁定依据：`SOUL/docs/integration/sage-repo-contribution-pointer-stable.md` §`sage_workflow`（复核后 supporting 3 / context 1 / none 7，candidate 归零）与 §source-pool-tier（外源池 T1、`not_in_selected_matrix`）。

## 1. 一句话诉求

将 `sage_workflow` 从「外源池 T1 参考仓」升格为**Sage 标准工作流的能力供给后台**：生产、自检、映射、留痕、以 supporting 身份投递候选；工作流运行、AccessPlan 签发、发布与经营裁定权全部保留在 soul/Store/CIG。

## 2. 一案两档

### 档 A（最小身份，申请即刻生效）：Store registry 上游数据源

- 本仓按 soul `capability-binding.v1.json` 11 字段与 `sage-access-plan-v1` PlanItem 形状，产出**可直接灌入的候选台账与投影件**（离线交付，不建端点——soul 已拦停"自造端点零调用方"）。
- 契约关系：本仓以第 4 份 consumer 身份 pin `SOUL/docs/contracts/`（已落 `contracts-pin.json`，`soul_commit=2dd55ce6…`），soul 升契约走四步锁步时本仓跟随重 pin。
- 对 soul 的新增要求：**零**（不新增 D 编号、不改契约正文、不开绑定通道）。
- 本仓已闭合/进行中的义务：唯一映射台账（WP-06）、卖家面 18 规则服务端剥离（WP-07）、门禁 fail-closed + 落库归因（WP-02/11）、上限 M2 自宣禁令（WP-03 措辞降级）。

### 档 B（晋升案，申请另立 D-NN 编号）：第七仓（正式能力来源仓）

晋升前置（本仓承诺自证，soul 复核）：

1. **许可门闭合**：catalog `author="Sage 官方精选"` 硬编码改为可寻址 maintainer 引用（WP-01 余项）；逐包 SPDX/来源三查记录（D-63）。
2. **源版本冻结**：每次供给提交附 `git HEAD + catalog_sha256 + registry sources.digests` 三元组（gate 产物自动携带）。
3. **净室与脱敏**：对外 feed 经 soul 18 条 `RULE-*` 服务端物理剥离，CI 三元组序列全等断言（WP-07）。
4. **candidate 复活路径**：现有 11 条能力边复核归零不申诉；新增候选一律走 `CapabilityCandidate` 台账 + soul 七步 SOP（快照→三查→贡献边复核→资产映射→净室抽取→准入演练→复盘冻结），证据上限自锁 M2。
5. **binding 通道依赖**：skill 类当前无 soul 绑定通道（分批规划稿地基缺口 4b）；晋升案不要求 soul 立即扩 schema，只要求扩通道时本仓台账可直接灌入。

## 3. 明确不诉求

- 不诉求工作流运行权（`workflow` 类整类判不可供给，8 条永久 `workflow-as-document`）。
- 不诉求 AccessPlan 签发、Receipt 上报、账务/租户实体（Store/宿主/企业控制面职责）。
- 不诉求 259 技能规模充当供给资本（soul 已判 bm25/experts 为 none/只供方法）。
- 不诉求任何 M3/M4、企业胜任或经营结论。

## 4. 请 soul 裁定的三问

Q1 档 A 最小身份是否即刻可行（无需新 D 编号，属既有外源池义务细化）？
Q2 档 B 是否值得另立 D-NN 并给出晋升判据清单？
Q3 `contracts-pin.json` consumer=sage_workflow 的第 4 份身份是否被承认，还是仅作为本仓内部纪律件？
