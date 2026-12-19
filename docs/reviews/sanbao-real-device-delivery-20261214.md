---
title: Sage 真机送达验收报告 (2026-12-14)
doc_type: review
module: lifecycle
topic: sanbao-real-device-delivery
status: active
created: 2026-12-14
updated: 2026-12-20
owner: self
source: user-executed
---

# Sage 真机送达验收报告

> 执行时间：您在本地 Sage 0.2.6 客户端操作
> 验收结果：见下文章节

## 前置条件（未满足不要开始，否则失败原因会被误判）

| 条件 | 判据 | 2026-12-20 实测 |
|---|---|---|
| 生产 feed 已升到 259 | `GET /api/market/v1/skills.json` → `total=259`、`kind` 计数 `{'skill':251,'workflow':8}` | **未满足**：生产 `total=251`、`kind` 字段全缺、无 `workflow-*` 条目；本地 `src/backend/app/data/market_catalog.json` 已是 259（sha `ce581174…`） |
| backend 已重启 | feed 条数变化（`_load_compiled_catalog` 带 `lru_cache(maxsize=1)`，只 rsync 不重启不生效） | 待执行 |
| 单文件可取 | `/api/market/v1/skills/workflow-market-selection/SKILL.md` → 200 | **未满足**：现返回 404（存量技能 `cbec-category-sourcing-report` 返回 200 / 3866 字节，说明路由本身正常） |

发布动作见 `docs/deploy/workflow-sagegogo.md` §更新发布。

## 验收目标条目（8 条编排说明书，均 1 文件、≤4.6K 字符）

`workflow-market-selection`(4526) / `workflow-content-brand`(3376) / `workflow-sales-conversion`(3337) /
`workflow-org-enablement`(2805) / `workflow-traffic-acquisition`(2909) / `workflow-data-insight`(2593) /
`workflow-product-listing`(2325) / `workflow-fulfillment-service`(2046)

存量对照 3 条：`cbec-category-sourcing-report`、`voc-single-post-intelligence-mining`、`da-social-sentiment-analyzer`。

## 需现场判读的风险点

- `min_sanbao_version` 全部为 `1.0.0`，本机客户端 0.2.6。若客户端按该字段做兼容性过滤，259 条会被整体判为不兼容——这是**供给侧字段口径问题**，不是送达失败，须单独记录并回改 `market_compiler.py`。
- 编排条目带 `presetUrl` / `expertBundleUrl`（对端零引用的自造端点）。按 T10 DoD：客户端对未知字段报错 = 立即回滚预留字段、feed 保持纯 V1，并在 ADR-0026 记修订。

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