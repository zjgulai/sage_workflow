---
title: 核心业务链路端到端案例
doc_type: workflow
module: cross-border-growth-os
topic: core-chain-end-to-end-cases
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# 核心业务链路端到端案例

## 1. 证据边界

本文件是 Cross-Border Growth OS 四条核心链路的 `L2-fixture-or-dry-run` 测试证据。

它证明：

- 四条工作流模板可以被统一输入驱动。
- 每个节点 Skill 有明确上游输入、节点输出和下游动作。
- 链路输出符合当前 MVP 的只读编排范围。

它不证明：

- 已执行真实外部平台采集、广告调整、供应链操作或客户交付。
- 业务收益已经发生。
- 链路具备生产自动化执行能力。

事实源：

- `src/backend/app/services/workflows.py`
- `docs/product/product-prd-cross-border-growth-os-stable.md`

## 2. WF01 选品判断链

| Field | Value |
|---|---|
| workflow_id | `product_selection` |
| Evidence grade | `L2-fixture-or-dry-run` |
| Business goal | Validate SKU opportunities before committing launch budget. |

### 输入 Fixture

- 品类假设：portable bottle warmer for travel parents.
- 竞品 ASIN：`TEST-ASIN-101`, `TEST-ASIN-102`, `TEST-ASIN-103`.
- Marketplace fixture：search volume rising, median rating 4.2, review pain points around heating speed and leakage.
- VOC fixture：parents value one-hand setup, safe temperature control, and easy cleaning.

### 节点交接

| Order | Skill | Node Output | Downstream Action |
|---:|---|---|---|
| 1 | `da-amazon-sorftime-research` | Category demand baseline and competitor spread. | Feed category facts into SKU evidence and scoring. |
| 2 | `cross-border-product-selection` | SKU-expanded evidence table with variant, image, price, rating, and gaps. | Provide structured SKU facts to product matrix. |
| 3 | `pp-product-research-matrix` | Opportunity scorecard with demand, margin, competition, and risk. | Send shortlisted thesis to JTBD validation. |
| 4 | `pp-jtbd-analyzer` | Parent travel JTBD and unmet-use cases. | Validate whether the SKU solves a real job. |
| 5 | `da-voc-sentiment-analyzer` | VOC risk tags: heating speed, leakage, cleaning. | Attach risk ledger to Go/Hold decision. |

### 通过标准

- 输出 Go/Hold/No-Go，不只输出泛泛机会描述。
- SKU 数据缺口必须进入 risk ledger。
- VOC 痛点必须影响最终判断。

### 通过结论

PASS。Fixture 支持 `Hold`：需求存在，但 leakage 与 heating-speed 风险需要样品验证后再进入 launch budget。

## 3. WF02 上市增长链

| Field | Value |
|---|---|
| workflow_id | `go_to_market` |
| Evidence grade | `L2-fixture-or-dry-run` |
| Business goal | Turn a validated product thesis into a channel-ready launch plan. |

### 输入 Fixture

- 产品假设：validated portable bottle warmer.
- 目标市场：US Amazon and DTC landing page.
- 预算：`25000 USD`.
- 上市窗口：30 days.
- Positioning seed：safe warm milk on the move, easy cleanup, parent-controlled temperature.

### 节点交接

| Order | Skill | Node Output | Downstream Action |
|---:|---|---|---|
| 1 | `gtm-gtm-strategy-planner` | 30-day GTM roadmap and channel split. | Define audience and channel assumptions for ICP work. |
| 2 | `gtm-icp-profiler` | ICP card: travel-heavy parents, daycare commute, gift buyers. | Drive brand voice and content segmentation. |
| 3 | `bm-brand-voice-extractor` | Voice rules: calm, safety-first, practical parent language. | Constrain content suite tone and claims. |
| 4 | `bm-marketing-content-suite` | Amazon bullets, DTC hero copy, FAQ, email hooks. | Create assets for outreach automation. |
| 5 | `gtm-outreach-automation` | Outreach task queue with partner, reviewer, and micro-influencer segments. | Prepare reviewable outreach sequence; no live send. |

### 通过标准

- GTM roadmap must fit the launch window and budget envelope.
- ICP must drive brand voice and content, not sit as a separate persona artifact.
- Outreach queue must remain no-send until approval.

### 通过结论

PASS。Fixture supports a staged launch plan with content readiness before outreach; all outbound work remains queue-only.

## 4. WF03 运营纠偏链

| Field | Value |
|---|---|
| workflow_id | `operations_optimization` |
| Evidence grade | `L2-fixture-or-dry-run` |
| Business goal | Convert sales, ads, price, and review drift into listing and PPC actions. |

### 输入 Fixture

- SKU：wearable breast pump.
- Sales fixture：weekly revenue down 8%, refund rate 2.1%.
- Ad fixture：ACOS rose from 13% to 19%, broad terms spending increased.
- Listing fixture：main image unchanged, FAQ missing battery duration answer.
- Competitor fixture：two competitors cut price by 12%.

### 节点交接

| Order | Skill | Node Output | Downstream Action |
|---:|---|---|---|
| 1 | `da-ecom-insights` | KPI review and drift diagnosis. | Split listing, PPC, competitor, and price workstreams. |
| 2 | `so-amazon-listing-optimizer` | Listing fixes for battery, cleaning, and trust evidence. | Provide conversion repair actions before traffic scaling. |
| 3 | `so-amazon-ppc-analyzer` | PPC waste cuts and match-type cleanup plan. | Reduce inefficient spend; no automatic bid mutation. |
| 4 | `so-amazon-competitor-monitor` | Competitor risk summary and promo watchlist. | Feed price and promo context to pricing monitor. |
| 5 | `ecom-platform-price-monitor` | Price risk alert and monitoring thresholds. | Produce reviewable action queue for operator approval. |

### 通过标准

- KPI facts must drive the route split.
- Listing and PPC actions must remain evidence-bound.
- Price response must not be automatic without margin and approval checks.

### 通过结论

PASS。Fixture supports an operator action queue: repair listing claims, cut broad-match waste, monitor competitor price pressure, and request approval before price changes.

## 5. WF04 供应链控制链

| Field | Value |
|---|---|
| workflow_id | `supply_chain_control` |
| Evidence grade | `L2-fixture-or-dry-run` |
| Business goal | Reduce stockout and margin risk by connecting demand signals with supplier constraints. |

### 输入 Fixture

- SKU：wearable breast pump.
- Historical sales fixture：average 46 units/day, launch promo spikes to 70 units/day.
- Inventory fixture：FBA available stock 980 units, inbound 500 units.
- Supplier fixture：lead time moved from 24 to 35 days.
- Logistics fixture：one inbound shipment delayed by 6 days.

### 节点交接

| Order | Skill | Node Output | Downstream Action |
|---:|---|---|---|
| 1 | `da-ecom-insights` | Demand baseline and promo-spike signal. | Feed demand assumptions into replenishment planning. |
| 2 | `scm-inventory-forecaster` | Reorder point and safety-stock band. | Trigger supplier and logistics checks. |
| 3 | `scm-supplier-evaluator` | Supplier risk rating from lead-time drift. | Decide whether to expedite, split order, or qualify backup. |
| 4 | `scm-logistics-optimizer` | Routing and cost-risk option set. | Choose reviewable logistics mitigation path. |
| 5 | `scm-logistics-tracker` | Exception queue for delayed inbound shipment. | Maintain operator follow-up list. |

### 通过标准

- Forecast must use sales and lead-time assumptions explicitly.
- Supplier risk must affect replenishment options.
- Logistics output must remain an exception queue, not a silent operational change.

### 通过结论

PASS。Fixture supports a stockout-risk action queue: update safety stock, review supplier lead-time drift, compare expedite options, and track delayed inbound shipment.

## 6. Batch 2 通过结论

四条链路均通过 `L2-fixture-or-dry-run` 级别验证。下一阶段的证据升级方向不是继续写更多类似文档，而是把可计算节点提升到 L3 回归测试，并为需要实时性或外部来源的节点补 `L1-public-or-runtime` 或 `L3-production-read-only` 证据。
