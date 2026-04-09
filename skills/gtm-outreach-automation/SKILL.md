---
name: gtm-outreach-automation
description: |
  Automate outreach campaigns for partnerships, influencer collaborations, and B2B lead generation.
  Use when user mentions "outreach automation", "email sequence", "influencer outreach",
  "partnership development", or requests help with scaling outreach efforts.
version: "1.0.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
---

# Outreach Automation

Scale outreach campaigns for partnerships, influencer collaborations, and B2B lead generation.

## 适用场景

- KOL/网红合作开发
- B2B潜在客户开发
- 渠道合作拓展
- 媒体关系建立
- 联盟营销招募

## 使用方法

1. 定义目标人群
2. 准备模板框架
3. 个性化内容生成
4. 跟踪效果

## 输入

- 目标列表（KOL/企业/媒体）
- 合作提案
- 邮件/消息模板
- 个性化变量

## 输出

- 个性化 outreach 消息
- 跟进序列
- 回复模板
- 效果追踪表

## 示例

### 输入
```
目标: 户外领域KOL (50人)
产品: 便携式蓝牙音箱
合作形式: 产品评测
```

### 输出
```
## Outreach消息

### 首封邮件模板
主题: 合作邀请 - XYZ Audio产品体验

Hi [Name],

关注到您在[平台]分享的户外内容...

[个性化内容]

希望邀请您体验我们的新品...

Best,
[Signature]

### 跟进序列
- Day 3: 温和跟进
- Day 7: 最后提醒
- Day 14: 关闭归档
```

## 注意事项

- 遵守反垃圾邮件法规
- 保持个性化，避免过度自动化
- 跟踪回复率优化

## 相关Skills

- [gtm-icp-profiler](./gtm-icp-profiler) - 目标画像
- [bm-marketing-content-suite](./bm-marketing-content-suite) - 内容支持

## When Not to Use

- 纯品牌内容营销
- 不需要个性化的群发
