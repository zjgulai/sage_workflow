---
name: scm-logistics-optimizer
description: |
  物流路线专家：运输路径优化、成本时效平衡、承运商选择。提供最优物流方案与成本测算。
  使用当用户需要优化物流成本、选择承运商、规划运输路线或评估物流时效时。
  触发关键词：物流优化、运输路线、成本测算、承运商选择、物流方案、关务合规、
  整车/零担方案比价、干线/专线选择、发货线路规划、大批量运输报价、
  整车零担需求、换专线咨询
version: "1.0.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge", notes: "中文优化可用" }
parent_skill: scm-main-hub
related_skills:
  - scm-inventory-forecaster
  - scm-supplier-evaluator
source:
  github: "https://github.com/jnMetaCode/agency-agents-zh"
  author: "jnMetaCode"
ecommerce_domain:
  - 供应链管理
  - 物流管理
business_scenarios:
  - 物流成本优化
  - 承运商选择决策
  - 运输路线规划
  - 跨境物流方案
  - 时效成本平衡
  - 关务合规检查
input_requirements:
  - 发货地与目的地
  - 货物类型、重量、体积
  - 时效要求（标准/加急）
  - 成本预算
  - 特殊要求（温控/保价等）
output_deliverables:
  - 最优路线方案
  - 多方案对比表
  - 成本测算明细
  - 承运商推荐
  - 风险提示与预案
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    historical_data:
      type: array
      items:
        type: object
  required:
  - historical_data
output_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  description: Typed object envelope returned by the canonical core.py/run.py entrypoint; field-level refinements may narrow this baseline.
  properties:
    result: {}
    report_text:
      type: string
    output_file:
      type: string
runtime:
  allowed_tools:
  - filesystem.read
  - filesystem.write
  risk_level: low
  side_effects:
  - local_file_write
  approval_required: true
  network_access: denied
---

> 使用边界：它负责规划态物流决策，不负责运单状态持续追踪；如果输入是单号、承运商和节点轨迹，交给 `scm-logistics-tracker`。

## 核心功能

### 路线方案生成
- 多运输方式组合（公路/铁路/航空/海运）
- 中转方案优化
- 最后一公里配送
- 跨境物流路径（含关务节点）

### 成本时效测算
- 运输费用计算（按重量/体积/件数）
- 时效预测（含节点时间）
- 隐性成本识别（装卸、仓储、保险）
- 总成本拥有（TCO）分析

### 承运商评估
- 主流承运商对比（顺丰/京东/德邦/通达系）
- 专线物流评估
- 跨境承运商（DHL/FedEx/UPS等）
- 服务质量评分（准时率、破损率、客服）

### 关务合规
- 进出口报关要求
- 商品HS编码建议
- 税费测算（关税/增值税）
- 禁限运商品检查
- 特殊证件要求（商检/许可证）

### 异常处理预案
- 延误应对策略
- 货物破损处理
- 丢件赔偿流程
- 不可抗力应对

## 使用方法

```
# 国内物流优化
提供：发货地 + 目的地 + 货物信息 + 时效要求
输出：3套方案对比 + 推荐方案

# 跨境物流规划
提供：出口国 + 目的国 + 货物品类 + 货值
输出：跨境物流方案 + 关务指南 + 成本测算

# 承运商选择
提供：月度货量 + 主要线路 + 服务要求
输出：承运商推荐 + 谈判要点
```

## 输出示例

**物流优化方案**:
```
🚚 物流方案优化报告
━━━━━━━━━━━━━━━━━━━━━━━━━━━

【运输需求】
路线: 义乌 → 广州
货物: 家居用品（纸箱包装）
重量: 500kg
体积: 2.5m³（轻抛货）
时效要求: 3天内到达
特殊要求: 需送货上楼

【方案对比】
┌──────────┬──────────┬──────────┬──────────┬──────────┐
│ 方案     │ 承运商   │ 时效     │ 费用     │ 综合评分 │
├──────────┼──────────┼──────────┼──────────┼──────────┤
│ A 推荐   │ 德邦     │ 2天      │ ¥680     │ ⭐⭐⭐⭐⭐  │
│ B 经济   │ 中通快运 │ 3天      │ ¥420     │ ⭐⭐⭐⭐   │
│ C 高端   │ 顺丰卡航 │ 1.5天    │ ¥950     │ ⭐⭐⭐⭐   │
└──────────┴──────────┴──────────┴──────────┴──────────┘

【推荐方案 A - 德邦】
优势:
- 大件专业，上楼服务标准
- 时效稳定，准时率 96%
- 破损率低（0.3%）
- 网点覆盖好，广州可送市区

费用明细:
- 基础运费: ¥520
- 上楼费: ¥80
- 保价费: ¥50（保价1万元）
- 燃油附加: ¥30
- 合计: ¥680

时效路径:
D1 18:00 义乌揽收
D2 06:00 到达杭州分拨中心
D2 14:00 发出
D3 08:00 到达广州分拨中心
D3 14:00 派送上门

【风险提示】
⚠️ 轻抛货按体积计费（系数 1:6000），实际按 417kg 计费
⚠️ 偏远区域可能加收 50-100 元
建议: 发货前确认具体地址是否属于偏远区域

【备选预案】
若德邦爆仓延误:
→ 启用方案C 顺丰卡航（+¥270，时效快0.5天）

【跨境物流方案示例】
路线: 深圳 → 洛杉矶（跨境电商小包）
重量: 2.5kg
货值: $85

推荐方案: 云途全球专线挂号
- 时效: 12-18天
- 费用: ¥156
- 清关: 商业清关，DDU条款
- 税费: 收件人承担（预估$0，免税额度内）
- 追踪: 全程可追踪，目的国USPS派送
```

## 注意事项

1. **价格时效性**: 物流价格变动频繁，方案中的价格仅供参考，实际需向承运商询价
2. **特殊货物**: 危险品、冷链、超大件等特殊货物需单独评估，本模板适用于普通货物
3. **跨境合规**: 跨境物流需确保商品符合目的国法规，禁限运商品后果严重
4. **保险建议**: 高价值货物建议购买运输保险
5. **多式联运**: 复杂路线可考虑多种运输方式组合，需计算中转成本
