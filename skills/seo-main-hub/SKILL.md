---
name: seo-main-hub
description: |
  跨境电商SEO与GEO优化主协调器。整合技术SEO审计、内容优化、竞品分析、多语言SEO、AI搜索优化五大模块，提供完整的SEO优化方案。
  使用当用户需要全方位SEO优化、不确定调用哪个具体SEO模块或多模块协同工作时。
  触发关键词：SEO优化、SEO主控、SEO方案、SEO整合、网站优化、搜索优化
version: "2.0.0"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
source:
  github: "https://github.com/AgriciDaniel/claude-seo"
  author: "AgriciDaniel"
ecommerce_domain:
  - 销售运营
  - 品牌营销
  - GTM市场推广
business_scenarios:
  - SEO整体规划
  - 多模块协同优化
  - SEO工作流编排
  - 复杂SEO项目管理
input_requirements:
  - 网站URL或页面信息
  - 优化目标（排名/流量/转化）
  - 目标市场/语言
  - 竞品信息（可选）
output_deliverables:
  - SEO整合方案
  - 子Skill调用建议
  - 优化路线图
  - 多模块协同策略
---

## 简介

`seo-main-hub` 是跨境电商SEO与GEO优化的主协调器，负责统筹以下5个专业SEO模块：

| 模块 | Skill | 核心功能 | 适用场景 |
|------|-------|---------|---------|
| 技术SEO | [seo-technical-audit](./seo-technical-audit) | 网站结构、性能、索引诊断 | 网站技术问题、速度优化 |
| 内容优化 | [seo-content-optimizer](./seo-content-optimizer) | 关键词、Title/Meta、内容质量 | 页面级优化、内容策略 |
| 竞品分析 | [seo-competitor-analyzer](./seo-competitor-analyzer) | 竞品对比、关键词差距、外链 | 竞争情报、超越策略 |
| 多语言SEO | [seo-multilingual](./seo-multilingual) | hreflang、多语言架构、地域定向 | 跨境多语言站点 |
| GEO/AI优化 | [seo-geo-optimizer](./seo-geo-optimizer) | AI搜索、Schema、AI Shopping | AI时代搜索可见性 |

## 典型工作流

### 工作流1：新站SEO启动
```
seo-technical-audit(技术基础诊断)
    ↓
seo-content-optimizer(核心页面优化)
    ↓
seo-competitor-analyzer(竞品差距分析)
    ↓
seo-geo-optimizer(Schema与AI优化)
```

### 工作流2：跨境电商多语言SEO
```
seo-multilingual(hreflang配置 + 地域定向)
    ↓
seo-content-optimizer(各语言内容本地化)
    ↓
seo-technical-audit(多语言技术架构)
```

### 工作流3：全面SEO审计
```
并行执行:
- seo-technical-audit(技术审计)
- seo-content-optimizer(内容审计)
- seo-competitor-analyzer(竞争分析)
    ↓
整合输出SEO优化路线图
```

## 使用方式

### 方式一：直接调用子模块
当需求明确时，直接调用具体模块：

```
# 技术诊断
使用 seo-technical-audit: https://example.com

# 内容优化
使用 seo-content-optimizer: 页面URL + 目标关键词

# 竞品分析
使用 seo-competitor-analyzer: 我的网站 + 竞品列表
```

### 方式二：协调器智能路由
当需求复杂或需要多模块协作时：

```
我需要提升独立站的自然流量
→ 协调器分析需求
→ 建议调用 技术审计 + 内容优化 + 竞品分析
→ 输出整合优化方案
```

## 模块选择指南

| 你的需求 | 推荐模块 | 输入 |
|---------|---------|------|
| 网站速度慢 | seo-technical-audit | 网站URL |
| 关键词排名差 | seo-content-optimizer | 页面URL + 关键词 |
| 想了解竞品策略 | seo-competitor-analyzer | 竞品URL |
| 做多语言站点 | seo-multilingual | 多语言页面列表 |
| AI搜索不可见 | seo-geo-optimizer | 产品/页面信息 |
| 全面SEO诊断 | seo-main-hub(协调器) | 网站URL + 目标 |

## 完整SEO项目示例

### 场景：跨境电商独立站SEO全面优化

**Phase 1: 技术基础**
- 使用 `seo-technical-audit` 诊断网站技术问题
- 输出：Core Web Vitals优化、移动适配修复、索引问题解决

**Phase 2: 内容与关键词**
- 使用 `seo-content-optimizer` 优化核心产品页
- 使用 `seo-competitor-analyzer` 发现关键词机会
- 输出：Title/Meta优化、内容扩充计划、关键词布局

**Phase 3: 多语言扩展**
- 使用 `seo-multilingual` 配置多语言站点
- 输出：hreflang配置、地域定向策略

**Phase 4: AI与结构化**
- 使用 `seo-geo-optimizer` 部署Product Schema
- 输出：AI搜索可见性提升、Featured Snippet优化

**Phase 5: 持续监控**
- 定期使用各模块复查
- 跟踪排名、流量、AI引用指标

## 注意事项

1. **模块依赖**: 建议优先进行技术审计，再优化内容
2. **数据连贯**: 多模块分析时，确保数据基准一致
3. **逐步实施**: SEO是长期工作，按优先级分阶段执行
4. **持续迭代**: 定期复查，根据数据调整策略
