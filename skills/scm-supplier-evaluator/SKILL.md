---
name: scm-supplier-evaluator
description: |
  供应商评估专家：1688背景调查、验厂评估、准入决策支持。提供供应商画像、风险评估与准入建议。
  使用当用户需要进行新供应商准入评估、1688店铺调查、供应商风险排雷或验厂准备时。
  触发关键词：供应商评估、1688调查、供应商准入、验厂评估、供应商背景调查、供应商风险、
  店铺资质核实、历史纠纷、产能核实、长期合作供应商、供应商画像
  边界：仅限供应商准入/验厂/采购评估；公司级尽调、融资估值、BD 合作方画像 → company-research。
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
  - scm-logistics-optimizer
source:
  github: "https://github.com/jnMetaCode/agency-agents-zh"
  author: "jnMetaCode"
ecommerce_domain:
  - 供应链管理
  - 供应商管理
business_scenarios:
  - 新供应商准入评估
  - 1688店铺背景调查
  - 供应商年度复审
  - 备选供应商筛选
  - 验厂准备与执行
input_requirements:
  - 1688店铺链接/ID
  - 供应商公司名称
  - 产品类别与需求
  - 合作规模预期
output_deliverables:
  - 供应商画像报告
  - 风险评估矩阵
  - 准入建议（通过/谨慎/拒绝）
  - 验厂Checklist
  - 备选供应商推荐
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  required:
  - supplier
  properties:
    supplier:
      type: object
      additionalProperties: true
    weights:
      type: object
      additionalProperties: true
    config:
      type: object
      additionalProperties: true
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
  - filesystem.write
  risk_level: low
  side_effects:
  - local_file_write
  approval_required: true
  network_access: denied
---

## 核心功能

### 1688店铺分析
- 店铺基础信息提取（成立时间、交易等级）
- 主营产品分析
- 历史交易数据分析
- 买家评价 sentiment 分析
- 动态评分追踪

### 企业工商信息核查
- 工商注册信息验证
- 注册资本与实缴资本
- 经营范围匹配度
- 法律诉讼与经营异常
- 知识产权（商标/专利）

### 供应能力评估
- 产能与交付能力
- 最小起订量（MOQ）
- 打样周期
- 大货交期
- 产能弹性（大促支持能力）

### 质量与合规评估
- 国标/行业标准符合性
- 质检报告审核
- 验厂 checklist 生成
- ISO等认证核查
- 环保/社会责任合规

### 风险评估
- 经营稳定性风险
- 质量一致性风险
- 交付准时性风险
- 价格波动风险
- 单一来源风险

## 使用方法

```
# 1688店铺快速评估
提供：1688店铺链接 + 产品需求
输出：店铺画像 + 初步风险评估

# 深度准入评估
提供：公司全称 + 合作规模 + 产品要求
输出：完整评估报告 + 准入建议 + 验厂清单

# 供应商对比
提供：2-3家供应商信息
输出：对比矩阵 + 推荐排序
```

## 输出示例

**供应商评估报告**:
```
🏭 供应商评估报告
━━━━━━━━━━━━━━━━━━━━━━━━━━━

【基本信息】
公司名称: 义乌市XX日用品有限公司
1688店铺: https://xxx.1688.com
评估日期: 2026-04-08

【工商信息】✅ 正常
- 注册时间: 2015-06-18（11年）
- 注册资本: 500万（实缴: 200万）
- 法人代表: 张某某
- 经营状态: 存续
- 法律诉讼: 1起（已结案，合同纠纷）
- 经营异常: 无

【1688店铺分析】
- 店铺等级: AA级
- 交易勋章: 3A
- 主营品类: 家居收纳（匹配度 95%）
- 近90天交易额: ¥2,340,000
- 买家评价: 4.8/5.0（基于1,240条评价）
- 复购率: 32%（行业平均 25%）
- 退款率: 2.1%（行业平均 3.5%）

【供应能力】
- 厂房面积: 3,000㎡
- 员工人数: 80-100人
- 日产能: 5,000件
- 最小起订量: 500件
- 打样周期: 5-7天
- 大货交期: 15-20天
- 大促产能: 可支持2倍扩产

【质量与合规】
- ISO9001: ✅ 认证（2022年）
- 产品质检报告: ✅ 提供
- 环保认证: ⚠️ 部分产品缺ROHS
- 社会责任: 无相关信息

【风险评估】
┌──────────────┬────────┬─────────────────────┐
│ 风险维度     │ 等级   │ 说明                │
├──────────────┼────────┼─────────────────────┤
│ 经营稳定性   │ 🟢 低  │ 11年老厂，经营稳健  │
│ 质量一致性   │ 🟡 中  │ 评价较好，建议验厂  │
│ 交付准时性   │ 🟢 低  │ 历史交期达成率 94%  │
│ 价格波动     │ 🟡 中  │ 原材料敏感产品      │
│ 单一来源     │ 🟢 低  │ 非独家，可替代      │
└──────────────┴────────┴─────────────────────┘

【准入建议】🟡 谨慎通过
- 综合评分: 78/100
- 建议: 可以合作，但需小单试水
- 首次合作建议: MOQ 500件试单
- 必做事项: 实地验厂 + 首批全检

【验厂Checklist】
□ 厂房实地考察（产能、设备、环境）
□ 质量管理体系核查
□ 现场抽样检测
□ 环保合规确认
□ 社会责任快速评估

【备选供应商】
1. 义乌市YY制品厂（评分 82分，交期更快）
2. 台州市ZZ日用品公司（评分 75分，价格更低）
```

## 注意事项

1. **数据来源**: 评估依赖1688公开数据和企业工商信息，深度尽调需人工补充
2. **数据时效**: 店铺数据可能滞后，建议结合实时沟通确认
3. **法务边界**: 供应商评估不能替代正式法务审核，合同条款需专业法务把关
4. **实地验证**: 高价值合作务必实地验厂，线上信息仅供参考
5. **动态监控**: 建议每季度回顾供应商表现，动态调整评级
