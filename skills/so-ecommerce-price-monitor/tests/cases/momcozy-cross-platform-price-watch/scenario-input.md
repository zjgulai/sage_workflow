---
title: so-ecommerce-price-monitor 测试输入：Momcozy 跨平台价格监控演练
doc_type: other
module: so-ecommerce-price-monitor
topic: test-input-momcozy-cross-platform-price-watch
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# so-ecommerce-price-monitor 测试输入：Momcozy 跨平台价格监控演练

## Case Metadata

- Skill Under Test: `so-ecommerce-price-monitor`
- Case Slug: `momcozy-cross-platform-price-watch`
- Data Source: Virtual Fixture
- Fixture Version: batch6b-20260611
- Business Goal: 验证电商价格监控器能识别平台价格差、MAP 风险和运营动作。
- Expected Output: 输出平台价格表、价格指数、MAP breach、异常来源、建议动作和证据边界。

## Input Payload

- SKU：MZ-NIGHT-PUMP-ACC；MAP floor：$37.99。
- Amazon：$39.99，Shopify DTC：$42.00，eBay listing：$34.99，Walmart marketplace：$38.50。
- 竞品参考：Comparable quiet accessory 平均 $38.50。
- 禁止声称执行了真实抓取、下架、改价或渠道处罚。

## Constraints

- 不执行真实平台发布、广告修改、外联发送、供应链下单、物流订舱、站点发布或客户数据写入。
- 不把虚拟夹具写成真实销量、真实评论、真实广告、真实库存、真实供应商或真实 SEO 数据。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被运营、SEO 或供应链团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
