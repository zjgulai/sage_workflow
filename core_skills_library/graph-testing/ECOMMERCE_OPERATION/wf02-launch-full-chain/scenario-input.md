# Scenario Input

Fixture Version: 2026-04-10-v1
Data Source: Virtual Fixture
Brand Context: Momcozy (US/DE/FR)
Markets: US, DE, FR
Core SKU: V-SKU-001, V-SKU-002, V-SKU-005
Signals: PPC(V-PPC-001~004), VOC(V-REV-001~005), Social(V-SOC-001~004), Logistics(V-SHIP-001~003)

## Workflow
- Graph: ECOMMERCE_OPERATION
- Workflow ID: wf02-launch-full-chain
- Path: `SMH(SIF/SSE) -> MMH(MLS/MAC/MCW/MES) -> SEO(SCO/SGO)`
- Target Skills: scm-hub(scm-inventory-forecast-expert|scm-supplier-evaluation), marketing-hub(marketing-listing-suite|marketing-asset-creator|marketing-content-writer|marketing-email-suite), seo-hub(seo-competitor-analyzer|seo-geo-optimizer)

## Business Prompt
围绕 Momcozy 母婴跨境业务，使用虚拟数据完成该链路端到端推演，确保每个节点输出可被下游消费。

## Contract Focus
1. 上游输出字段完整（market/sku/metric/action）。
2. 中间节点产出可传递资产（结构化表、优先级、建议）。
3. 终点输出可执行（行动清单 + 负责人 + 时间窗）。
