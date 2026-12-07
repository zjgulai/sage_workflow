---
name: cbec-category-sourcing-report
description: |
  生成跨境电商品类的完整商业可行性报告，涵盖全球趋势、价格段、用户痛点和供应链评估。当用户提及"可行性报告"、"品类分析"、"选品报告"、"供应链评估"、"跨境选品"或需要全面的品类市场分析时使用。
  触发词：可行性报告、品类分析、选品报告、供应链评估、跨境选品。
version: "1.0.0"
complexity: "minimal"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    products:
      type: array
      items:
        type: object
  required:
  - products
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

# 跨境品类商业可行性报告

## 执行规则

收到品类关键词后，按以下五个模块顺序输出报告。**每个模块必须通过对应的 Gate 验证后才能输出，否则按降级规则处理。​**

---

## A. 全球销售趋势

搜索该品类的全球市场规模与 CAGR，按北美（份额领先）、亚太（增速领先）、欧洲（稳健增长）三个区域拆分，并输出分年龄段的消费者采用率数据。

**Gate A**：必须引用 ≥2 个市场研究来源，否则标注"数据来源单一，仅供参考"。

**注意**：若建议亚太作为首发市场，需主动提示：亚太消费者价格敏感度高，新品牌在 \$150-\$250 价位的转化率显著低于北美，建议首发聚焦北美后再横向扩展。

---

## B. 价格段分布

按 Budget / Mid-Range / Premium / Luxury 四段拆分，每段输出：价格区间、核心功能、目标用户、市场份额，并附 1-2 个平台在售产品（含实际售价与 MOQ）作为锚点。

**Gate B**：每个价格段必须有平台在售品锚定，否则标注"暂无平台数据，以市场报告估算"。

---

## C. 用户痛点

从用户评论与研究文献中提取高频痛点，按 High / Moderate 分级。每个痛点必须连接至少一个产品机会点，无法连接的痛点直接删除，不单独输出。

**注意**：若建议加入订阅服务，需主动提示：订阅模式须建立在硬件精度信任之后，冷启动阶段直接推订阅会导致用户流失率极高。

---

## D. 供应链成熟度

用以下量化指标替代主观描述，并列出 ≥3 家验证供应商（含评分、复购率、响应时长、认证状态）：

- OEM/ODM 可用性（头部供应商覆盖率%）
- 最低起订量下限
- CE/FCC/RoHS 覆盖率% 与 ISO 13485 覆盖率%
- 工厂面积与员工人数范围
- 标准交期天数范围

**Gate D**：供应商卡片不足 3 家时，标注"建议人工核验"并给出搜索关键词。

**注意**：
- 若品类涉及医疗级市场，需提示：CE ≠ CE MDR，进入欧洲医疗级市场须核查供应商是否持有 ISO 13485 + CE MDR，否则存在海关拦截风险。
- 若供应商评价数量 <100，需提示：复购率高但基数小，不代表大批量交付能力，须交叉验证工厂规模。

---

## E. 轻定制建议

按以下三阶段框架输出，每阶段必须包含定制类型、成本增幅%、MOQ 要求、建议合作供应商、投资门槛数字。不允许输出"视情况而定"类表述。

```
阶段一（0-6个月）：品牌贴标
  成本增幅：+5-10%  |  MOQ：1-100 件  |  投资门槛：$50,000-$100,000
  目标价位：$100-$250

阶段二（6-18个月）：功能选配
  成本增幅：+15-25%  |  MOQ：100-500 件  |  投资门槛：$200,000-$500,000
  可加入订阅制服务层（须先完成阶段一验证）

阶段三（18个月+）：完整 OEM
  成本增幅：+50-100%  |  MOQ：500-1000 件  |  投资门槛：$500,000-$1,000,000+
  适合医疗级或细分高端市场（须核查 ISO 13485 + CE MDR）
```

---

## 降级处理规则

数据不足时不得用模糊语言掩盖，必须：
- 明确标注"数据来源不足"并说明缺失项
- 供应商不足时标注"建议人工核验"并给出搜索关键词
- 无法量化时用区间表达并标注置信度（高/中/低）
