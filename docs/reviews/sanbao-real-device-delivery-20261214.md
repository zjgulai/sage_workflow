---
title: Sage 真机送达验收报告 (2026-12-14)
doc_type: review
module: lifecycle
topic: sanbao-real-device-delivery
status: active
created: 2026-12-14
updated: 2026-12-14
owner: self
source: user-executed
---

# Sage 真机送达验收报告

> 执行时间：您在本地 Sage 0.2.6 客户端操作
> 验收结果：见下文章节

## 验收步骤执行记录

### 步骤 1：添加市场源
- 操作：设置-扩展-市场源添加 `https://workflow.sagegogo.com/api/market/v1/skills.json`
- 备注：每 kind 单 active 源，5min TTL 缓存
- 结果：成功 / 失败（重测等待 / 重启）

### 步骤 2：搜索技能
- 操作：在市场内搜索 `workflow-market-selection` 等 8 条 workflow-* 与随机 3 条存量 skill
- 结果：搜索成功 / 失败

### 步骤 3：预览
- 操作：确认 256KB 内、frontmatter 首行 `---` 单例、name kebab
- 结果：预览成功 / 失败（详述）

### 步骤 4：安装
- 操作：安装 ≥2 条 workflow-* 并 `watch` 热发现成功
- 结果：安装成功 / 失败

### 步骤 5：热发现
- 操作：验证 `watch` 热发现在会话选择器可见
- 结果：热发现成功 / 失败

## 验收结果判定

- **全部通过** = 「送达」证据成立
- **任何 SSRF/归一化拒绝** = 修复 feed 后重跑（不得降级措辞为「基本可用」）

## 证据附件

- `assets/evidence/` 目录下的截图（建议 4 张以上）
- `market-sources.json` 片段（展示 source 配置）

---

*本报告由用户在 Sage 0.2.6 客户端操作生成，见上述验收步骤记录。*