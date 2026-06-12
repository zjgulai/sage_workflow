---
title: seo-main-hub 测试输入：Momcozy SEO 工作流路由演练
doc_type: other
module: seo-main-hub
topic: test-input-momcozy-seo-workflow-routing
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# seo-main-hub 测试输入：Momcozy SEO 工作流路由演练

## Case Metadata

- Skill Under Test: `seo-main-hub`
- Case Slug: `momcozy-seo-workflow-routing`
- Data Source: Virtual Fixture
- Fixture Version: batch6b-20260611
- Business Goal: 验证 SEO 主控 Hub 能把宽泛 SEO 需求拆成技术、内容、GEO 和多语言子任务。
- Expected Output: 输出子 Skill 路由、执行顺序、输入缺口、证据等级和交付清单。

## Input Payload

- 用户需求：为 Q3 Momcozy 夜间泵奶配件做 SEO readiness plan。
- 已知问题：页面速度偏慢、内容薄、FAQ 缺失、DE/FR 本地化页面即将上线。
- 期望：先排查技术阻塞，再规划内容和 AI 搜索覆盖，最后处理 hreflang。
- 禁止主控 Hub 直接冒充所有子 Skill 完成真实审计。

## Constraints

- 不执行真实平台发布、广告修改、外联发送、供应链下单、物流订舱、站点发布或客户数据写入。
- 不把虚拟夹具写成真实销量、真实评论、真实广告、真实库存、真实供应商或真实 SEO 数据。
- 结论必须回到输入证据，缺失数据必须显式标注。

## Success Criteria

- 触发条件与 Skill 职责一致。
- 输出能被运营、SEO 或供应链团队直接复核。
- 包含证据边界和残余风险。
- validation 指向既有 success-case，不新增重复成功案例。
