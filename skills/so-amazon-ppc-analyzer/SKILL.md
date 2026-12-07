---
name: so-amazon-ppc-analyzer
description: |
  诊断和优化 Amazon PPC / Amazon Ads 广告活动，降低 ACoS、提升 ROAS 并识别浪费花费。
  本技能用于 Amazon SP/SB/SD 分层审计、搜索词报告分析、否定词建议、预算重分配、
  0-100 广告健康评分，以及用户提及 "PPC analysis"、"ACoS too high"、
  "Sponsored Products"、"Amazon Ads audit"、"ROAS improvement" 或亚马逊广告账户问题时。
  中文补充：SP/SB/SD 广告结构审计、自动与手动分层、高花费无转化词、
  广告账户结构优化、搜索词分层、否定词清单。
  边界：仅限 Amazon PPC/广告；Google/Meta/TikTok 等多平台广告账户审计与预算分配
  → mkt-paid-ads。
version: "1.0.1"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
source_signals:
  - core_skills_library/跨境电商AI skills 日报20260602.md: claude-ads Amazon Ads extraction
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    campaign_data:
      type: object
      additionalProperties: true
  required:
  - campaign_data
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

# Amazon PPC Analyzer

分析 Amazon PPC 广告，定位浪费花费、结构问题、关键词机会和预算错配。

核心原则：只输出可审核的优化建议，不直接替用户改竞价、暂停广告或批量添加否定词。

## 适用场景

- ACoS高于目标值时的诊断优化
- 搜索词报告分析
- 自动竞价策略制定
- 广告活动结构优化
- 预算分配建议
- SP / SB / SD 广告分层审计
- 全账户广告健康评分和优先行动队列

## 使用方法

1. 导出Amazon广告搜索词报告
2. 上传CSV文件或提供数据
3. 补充 Campaign / Ad Group / Targeting / Budget / Placement 报告
4. 设定目标 ACoS、归因窗口和品类阶段
5. 获取健康评分、证据表和优化建议
6. 人工审核后再执行账户操作

## 输入

- 搜索词报告CSV（Search Term Report）
- 广告活动报告
- Targeting 报告
- Placement 报告（可选）
- SKU / ASIN / Listing 转化信息（可选）
- 目标ACoS
- 当前预算限制

## 输出

- 浪费花费识别报告
- 高绩效关键词清单
- 否定关键词建议
- 竞价调整建议
- 预算重分配方案
- 优化后预期效果
- 0-100 Amazon Ads 健康评分
- SP / SB / SD 分层问题清单
- P0/P1/P2 优先行动队列

## 审计维度

| 维度 | 检查重点 |
|---|---|
| Tracking | 归因窗口、订单口径、广告销售与自然销售拆分 |
| Structure | Campaign 命名、自动/手动分层、品牌词/非品牌词隔离 |
| Search Terms | 高花费无转化词、低 ACoS 扩量词、否定词候选 |
| Bidding | 竞价过高、Top of Search 溢价、动态竞价策略 |
| Budget | 日预算耗尽、预算错配、成熟/测试 Campaign 比例 |
| Listing Dependency | CTR 和 CVR 下滑是否来自主图、标题、价格或库存 |

## 评分输出

```markdown
## Amazon Ads Health Score
- Overall: 68/100
- Search term hygiene: 54/100
- Budget allocation: 72/100
- Campaign structure: 61/100
- Expansion opportunities: 78/100

## Priority Actions
1. P0: 修复追踪或口径问题
2. P1: 处理高花费无转化 Search Terms
3. P2: 给低 ACoS 高转化词独立建 Campaign
4. P3: 检查 Listing 转化依赖项
```

## 示例

### 输入
```
目标ACoS: 25%
当前ACoS: 35%
搜索词报告: [CSV数据]
```

### 输出
```
## 浪费花费分析
- 识别出 $4,300 无转化花费
- 12个关键词建议加入否定词

## 优化建议
1. 暂停低效广告活动: Campaign-XYZ
2. 降低竞价: keyword-abc (当前$2.5 → 建议$1.8)
3. 增加预算: 高转化活动 Campaign-ABC
4. 新增否定词: [list of keywords]

## 预期效果
优化后预计ACoS降至 22%
```

## 注意事项

- 所有操作建议人工审核后再执行
- 设置竞价上限防止失控
- 关注归因周期（7天/14天）
- 区分自动和手动广告策略
- 不把 Amazon Ads 通用审计结论替代品类、Listing 和库存诊断

## 相关Skills

- [da-ecom-insights](./da-ecom-insights) - 整体销售数据分析
- [so-amazon-listing-optimizer](./so-amazon-listing-optimizer) - Listing质量影响广告表现
- [mkt-paid-ads](./mkt-paid-ads) - 多平台广告账户审计

## When Not to Use

- 非Amazon广告平台（如Google Ads, Meta Ads）
- 需要AI直接自动调整竞价时（本Skill仅提供分析建议）
