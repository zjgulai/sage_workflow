---
name: bm-seo-geo-optimizer
description: |
  Optimize content for both traditional SEO and Generative Engine Optimization (GEO).
  Use when user mentions "SEO optimization", "search ranking", "GEO", "AI search optimization",
  "keyword research", or requests help with improving content visibility in search engines and AI systems.
version: "1.0.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
---

# SEO/GEO Optimizer

Optimize content for traditional search engines (SEO) and AI generative engines (GEO).

## 适用场景

- 独立站SEO优化
- 博客文章优化
- AI搜索可见性提升
- 关键词研究与布局
- 内容结构优化

## 使用方法

1. 提供现有内容或主题
2. 指定目标关键词
3. 获取优化建议

## 输入

- 现有内容（或内容主题）
- 目标关键词
- 目标平台（Google/Bing/ChatGPT等）
- 竞争对手URL（可选）

## 输出

- SEO优化建议
- GEO优化建议
- 关键词布局方案
- 内容结构调整
- 元标签建议

## 示例

### 输入
```
内容: 便携式蓝牙音箱产品页
目标关键词: best portable bluetooth speaker, outdoor speaker
```

### 输出
```
## SEO优化建议

### 技术SEO
- 标题标签: Best Portable Bluetooth Speaker 2026 | Brand
- Meta描述: 控制在155字符内
- 结构化数据: 添加Product Schema

### 内容SEO
- H1: 包含主关键词
- 内容长度: 建议1500+词
- 内链: 链接到相关文章

### GEO优化
- 问答格式: 添加FAQ区块
- 结构化: 使用列表和表格
- E-E-A-T: 添加作者信息和引用
```

## 注意事项

- SEO和GEO策略有所不同
- 关注搜索意图匹配
- 定期跟踪排名变化

## 相关Skills

- [bm-marketing-content-suite](./bm-marketing-content-suite) - 内容生成
- [bm-viral-video-analyzer](./bm-viral-video-analyzer) - 视频SEO

## When Not to Use

- Amazon平台优化（使用amazon-listing-optimizer）
- 纯付费广告投放
