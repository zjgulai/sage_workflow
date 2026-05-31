---
title: Momcozy 虚拟测试夹具
doc_type: other
module: tests
topic: momcozy-fixtures
status: stable
created: 2026-04-10
updated: 2026-05-31
owner: self
source: human+ai
---

# MOMCOZY Test Fixtures (Virtual Data Only)

## Scope

本夹具用于 `skills/` 目录业务向 Skill 的统一测试输入，覆盖 Momcozy 品牌出海场景（母婴跨境电商）。  
所有数据均为虚拟构造，仅用于测试与结构验证，不代表真实经营数据。

## Privacy Rules

- 禁止出现真实用户姓名、地址、邮箱、手机号、订单号、支付信息。
- 所有 ID 使用前缀 `V-`（virtual），例如 `V-ORDER-0001`。
- 所有渠道账号使用 `@example.test` 域名。
- 输出报告必须包含一行声明：`Data Source: Virtual Fixture`

## Business Context

- Brand: `Momcozy` (test context)
- Markets: `US`, `DE`, `FR`
- Categories:
  - wearable breast pump
  - nursing bra
  - milk storage bags
- Channels:
  - Amazon US / DE / FR
  - Shopify DTC
  - TikTok / Instagram / Reddit (marketing data simulation)

## Core Product Fixtures

| sku_id | product_name | category | market | price_usd | rating | review_count |
|---|---|---|---|---:|---:|---:|
| V-SKU-001 | CozyPump S1 | wearable breast pump | US | 159.00 | 4.4 | 2380 |
| V-SKU-002 | CozyPump S1 Pro | wearable breast pump | US | 199.00 | 4.3 | 1260 |
| V-SKU-003 | ComfortBra M2 | nursing bra | US | 39.00 | 4.5 | 980 |
| V-SKU-004 | MilkBag 240ml 50pk | milk storage bags | US | 26.00 | 4.2 | 1540 |
| V-SKU-005 | CozyPump S1 EU | wearable breast pump | DE | 169.00 | 4.1 | 620 |
| V-SKU-006 | ComfortBra M2 EU | nursing bra | FR | 42.00 | 4.3 | 410 |

## Competitor Fixtures (ASIN-like)

| comp_id | market | category | price_usd | rating | notes |
|---|---|---|---:|---:|---|
| V-ASIN-C001 | US | wearable breast pump | 149.00 | 4.1 | lower price, weaker battery |
| V-ASIN-C002 | US | wearable breast pump | 219.00 | 4.6 | premium position |
| V-ASIN-C003 | DE | wearable breast pump | 179.00 | 4.0 | promo-heavy |
| V-ASIN-C004 | FR | nursing bra | 36.00 | 4.2 | low-price challenger |

## Sales CSV Fixture (for da/ecom skills)

```csv
order_id,date,market,channel,sku_id,units,net_revenue_usd,cogs_usd,ad_spend_usd,refund_usd
V-ORDER-0001,2026-03-01,US,Amazon,V-SKU-001,12,1908,840,220,35
V-ORDER-0002,2026-03-01,US,Shopify,V-SKU-003,20,780,260,90,12
V-ORDER-0003,2026-03-02,DE,Amazon,V-SKU-005,8,1352,640,180,28
V-ORDER-0004,2026-03-02,FR,Amazon,V-SKU-006,14,588,224,70,5
V-ORDER-0005,2026-03-03,US,Amazon,V-SKU-002,10,1990,980,300,45
```

## Amazon PPC Fixture

| campaign_id | market | keyword | impressions | clicks | cpc_usd | spend_usd | orders | sales_usd |
|---|---|---|---:|---:|---:|---:|---:|---:|
| V-PPC-001 | US | wearable breast pump hands free | 52000 | 1420 | 1.12 | 1590 | 112 | 17808 |
| V-PPC-002 | US | breast pump quiet | 21000 | 520 | 1.35 | 702 | 26 | 4134 |
| V-PPC-003 | DE | milchpumpe tragbar | 18000 | 410 | 1.08 | 443 | 18 | 3042 |
| V-PPC-004 | FR | tire lait mains libres | 15000 | 290 | 1.21 | 351 | 13 | 2197 |

## VOC / Review Fixture

```text
[US][V-REV-001] Love portability, but suction drops after 20 mins.
[US][V-REV-002] Quiet in office, app pairing unstable.
[DE][V-REV-003] Gute Saugleistung, aber Reinigung dauert zu lang.
[FR][V-REV-004] Bon confort, autonomie batterie insuffisante.
[US][V-REV-005] Bra size guide is confusing, had to exchange.
```

## Social Sentiment Fixture

| post_id | channel | market | sentiment | topic | engagement |
|---|---|---|---|---|---:|
| V-SOC-001 | Reddit | US | positive | portable pumping at work | 340 |
| V-SOC-002 | Instagram | US | neutral | product unboxing | 210 |
| V-SOC-003 | TikTok | DE | negative | battery duration | 430 |
| V-SOC-004 | Reddit | FR | negative | cleaning complexity | 95 |

## Logistics Fixture

| shipment_id | route | carrier | eta_days | on_time_rate | issue_flag |
|---|---|---|---:|---:|---|
| V-SHIP-001 | CN-US-WEST | Carrier-A | 12 | 0.92 | none |
| V-SHIP-002 | CN-DE-HAM | Carrier-B | 15 | 0.86 | customs_delay |
| V-SHIP-003 | CN-FR-MRS | Carrier-C | 14 | 0.89 | none |

## Test Prompts (Reusable)

1. Sales Ops: `基于虚拟 PPC 与销量数据，给出 7 天内预算重分配建议，并标注风险。`
2. Data Insights: `基于 sales csv 与 review 文本，生成 KPI 树与前三个结构性问题。`
3. Product Planning: `结合竞品与 VOC，提出下一代可穿戴吸奶器 3 个优先改进点。`
4. Brand Marketing: `面向 US/DE/FR 三市场生成差异化卖点文案，每市场 3 条。`
5. SCM: `根据物流与销量节奏，输出 4 周补货建议和供应风险提示。`
6. GTM: `为欧洲新市场制定 30 天试投放节奏与内容分发计划。`

## Output Compliance

每个 Skill 的 `tests/momcozy/scenario-output.md` 需包含：

- `Fixture Version: 2026-04-10-v1`
- `Data Source: Virtual Fixture`
- `Skill Under Test: <skill-name>`
- `Pass/Fail + Rationale`
