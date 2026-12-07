---
name: seo-technical-audit
description: |
  技术SEO审计工具（解耦版）。支持多种审计引擎：Lighthouse、PageSpeed Insights API、自定义爬虫。提供网站结构分析、页面速度检测、移动端适配检查、索引状态诊断等技术优化建议。
  使用当用户需要诊断网站技术SEO问题、优化网站性能、提升搜索引擎抓取效率时。
  触发关键词：技术SEO审计、网站结构分析、页面速度优化、移动适配检查、索引诊断
version: "2.0.0"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
parent_skill: seo-main-hub
related_skills:
  - seo-content-optimizer
  - seo-geo-optimizer
source:
  github: "https://github.com/AgriciDaniel/claude-seo"
  author: "AgriciDaniel"
ecommerce_domain:
  - 销售运营
  - 品牌营销
business_scenarios:
  - 网站技术诊断
  - Core Web Vitals优化
  - 爬虫抓取优化
  - 网站架构重构
input_requirements:
  - 目标网站URL
  - 审计引擎选择（可选）
  - API凭证（如使用PSI）
output_deliverables:
  - 技术SEO审计报告
  - 问题优先级清单
  - 修复建议方案
  - 性能优化指南
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    rules:
      type: object
      additionalProperties: true
  required:
  - rules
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

## 审计引擎架构

本 Skill 采用**多引擎架构**解耦外部依赖：

```
┌─────────────────────────────────────────────────────────┐
│                     SEOAuditor                          │
│  ┌──────────────┐  ┌──────────────┐  ┌──────────────┐  │
│  │  Lighthouse  │  │ PageSpeed    │  │   Custom     │  │
│  │    Engine    │  │  Insights    │  │   Crawler    │  │
│  └──────┬───────┘  └──────┬───────┘  └──────┬───────┘  │
│         └──────────────────┴──────────────────┘         │
│                      统一接口层                          │
└─────────────────────────────────────────────────────────┘
```

**支持的审计引擎**:
| 引擎 | 类型 | 安装要求 | 说明 |
|------|------|---------|------|
| `lighthouse` | 本地工具 | npm install -g lighthouse | 完整性能审计 |
| `pagespeed_insights` | API | GOOGLE_PSI_API_KEY | 远程审计，无需安装 |
| `custom_crawler` | 内置 | 无 | 基础检查，始终可用 |

### 引擎选择优先级
1. **Lighthouse**（首选）：本地完整审计，最准确
2. **PageSpeed Insights**（备用）：远程 API，无需安装
3. **Custom Crawler**（降级）：基础检查，始终可用

## 快速开始

### 使用 Custom Crawler（无需配置）

```python
from audit_engines import get_audit_engine

# 基础爬虫始终可用
engine = get_audit_engine('custom_crawler')
report = engine.audit('https://example.com')
print(f"SEO Score: {report.scores.get('seo', 0)}")
```

### 使用 Lighthouse（推荐）

```bash
# 安装 Lighthouse
npm install -g lighthouse

# 验证安装
lighthouse --version
```

```python
from audit_engines import get_audit_engine

engine = get_audit_engine('lighthouse')
report = engine.audit('https://example.com', preset='desktop')
print(f"Performance: {report.scores.get('performance', 0)}")
print(f"LCP: {report.metrics.get('lcp', 0)}ms")
```

### 使用 PageSpeed Insights API

```bash
# 设置 API Key
export GOOGLE_PSI_API_KEY="your_api_key"
```

```python
from audit_engines import get_audit_engine

engine = get_audit_engine('pagespeed_insights')
report = engine.audit('https://example.com', strategy='mobile')
```

## 降级策略

当首选引擎不可用时，自动降级：

```python
from audit_engines.factory import create_seo_auditor

# 自动检测并选择可用引擎
auditor = create_seo_auditor()
report = auditor.audit('https://example.com')

# 降级链: lighthouse → pagespeed_insights → custom_crawler
```

## 核心功能

### 网站结构审计
- URL结构分析（层级、可读性、关键词）
- 内部链接架构评估
- 网站地图(Sitemap)完整性
-  robots.txt配置检查
- 面包屑导航优化

### 页面性能分析
- Core Web Vitals检测（LCP/FID/CLS）
- 页面加载速度测试
- 资源优化建议（图片/JS/CSS压缩）
- 服务器响应时间
- CDN配置评估

### 移动端适配
- 移动友好性测试
- 响应式设计检查
- 移动端速度优化
- AMP页面评估
- 触控元素间距

### 索引与抓取
- 索引状态诊断
- 爬虫预算优化
- 重复内容检测
- 301/302重定向检查
- 404错误页面处理
- Canonical标签配置

## 使用方法

```
# 完整技术审计
提供网站URL → 输出全面技术审计报告

# 专项诊断
提供URL + 关注领域（速度/移动/索引）→ 输出专项报告

# 修复验证
提供修复后的URL + 原问题清单 → 输出验证报告
```

## 输出示例

**技术SEO审计报告**:
```
🔧 技术SEO审计报告
━━━━━━━━━━━━━━━━━━━━━━━━━━━

【网站信息】
目标: https://example.com
审计日期: 2026-04-08
工具: Lighthouse + 自定义爬虫

【Core Web Vitals】⚠️ 需改进
LCP (最大内容绘制): 2.8s ⚠️ (建议 < 2.5s)
FID (首次输入延迟): 45ms ✅ (建议 < 100ms)
CLS (累积布局偏移): 0.15 ⚠️ (建议 < 0.1)

【性能优化建议】
高优先级:
- [ ] 压缩首页Hero图片（当前1.2MB → 建议 < 300KB）
- [ ] 延迟加载非首屏图片
- [ ] 启用Gzip压缩（当前节省65%）
- [ ] 移除未使用的JavaScript（发现3个阻塞资源）

中优先级:
- [ ] 启用浏览器缓存（当前缓存策略缺失）
- [ ] 优化第三方脚本加载（Google Tag Manager）

【移动端适配】✅ 良好
- 视口配置: ✅ 正确
- 字体大小: ✅ 可读
- 触控目标: ⚠️ 3个按钮间距不足（< 48px）

【索引状态】⚠️ 发现问题
- 已索引页面: 1,245
- 被排除页面: 89 ⚠️
  - 重复内容: 34页
  - 301重定向: 28页
  - 404错误: 15页
  - noindex标签: 12页

【网站结构】
URL层级: 平均3.2层（建议 ≤ 3层）
内部链接: 平均15个/页（良好）
孤立页面: 发现12页（无内部链接指向）

【修复优先级】
P0（立即处理）:
1. 修复15个404错误页面
2. 解决34个重复内容问题（添加Canonical）

P1（本周完成）:
3. 压缩首页图片资源
4. 优化CLS布局偏移

P2（本月完成）:
5. 优化JavaScript加载
6. 完善缓存策略

【预期效果】
修复P0+P1问题后预计:
- 页面速度提升 40%
- 移动端评分从 72 → 90+
- 索引覆盖率提升 15%
```

## 架构变更记录

| 版本 | 变更 | 日期 |
|------|------|------|
| v2.0.0 | 解耦外部依赖，引入多审计引擎架构 | 2026-04-08 |
| v1.0.0 | 初始版本，依赖本地 Lighthouse | - |

## 注意事项

1. **引擎安装**: Lighthouse 需要 Node.js 环境，如未安装会自动降级
2. **API 配额**: PageSpeed Insights 有每日配额限制
3. **降级策略**: 引擎不可用时自动降级到 Custom Crawler
4. **动态网站**: SPA/JS渲染网站需要额外检查服务端渲染(SSR)
5. **抓取频率**: 避免频繁审计导致服务器负载过高
6. **持续监控**: 技术SEO需定期复查，建议每月一次
