---
title: sanbao-preset-catalog-v1 协议 RFC（Draft）
doc_type: architecture
module: lifecycle
topic: sanbao-preset-catalog-rfc
status: draft
created: 2026-12-14
updated: 2026-12-14
owner: self
source: ADR-0026
---

# RFC: sanbao-preset-catalog-v1

> 上游架构：`docs/adr/ADR-0026-sanbao-two-track-delivery-platform.md`
> 对应规格：`docs/product/sanbao-delivery-platform-v2.md`（Spec #38，W4）
> 追踪入口：GitHub Spec #31 · Tickets #32–#37 已收口
> 约束声明：**本阶段仅落盘规划与 RFC 文档，不向 `zjgulai/Sanbao` 提出 PR / ADR。待对端窗口开启后方可提交 PR / ADR。

---

## 1. 概述

定义 `sanbao-preset-catalog-v1` 这一新的 adapter kind，实现以下功能：

1. **专家套装载荷**：每位数字员工的 `SOUL` 摘要、全部已编译技能包引用及所需 MCP 连接器并集
2. **工作流结构**：8 个场景的阶段图 JSON Schema，包含阶段、目标技能名、进入条件/交接物
3. **更新清单**：`kind`、`presetUrl`、`expertBundleUrl` 三字段的版本变更检测与迁移路径
4. **失败/世代漂移语义**：当客户端检测到 preset 版本变更或技能列表异化时的处理规范
5. **分阶段迁移**：
   - 阶段一：只读展示（preset 仅在市场页展示，不可安装）
   - 阶段二：有限安装（单条 preset 安装，带 dependency warning）
   - 阶段三：全套装载（所有 preset 进入 skills/ 并激活）

## 2. 适配对接

### 2.1 ADR-0517 D5 对齐

> **ADR-0517 D5 条款**：市场目录条目必须携带安装载荷才可「获取」。

本 RFC 在以下两点与 ADR-0517 D5 保持一致：

1. **条目必须携带安装载荷**：preset 载荷必须包含 `skill 引用清单` 而非仅为名称标签
2. **条目必须携带 MCP 配置模板**：`presetUrl` 字段声明所需 MCP 连接器，用户在客户端须自行决策是否信任并配置

> **一致性验证**：对端可在其 ADR-0517 正文中检查 `presetUrl` 是否存在，若存在则视为已完成 D5 的最低改动；若不存在，则需先行补齐后方可进行后续阶段。

### 2.2 ADR-0532 对齐

> **ADR-0532 条款**：两阶段一次性 `previewId` 预检。

本 RFC 在以下两点与 ADR-0532 保持一致：

1. **两阶段预检机制**：`previewId` 生成流程包含「可读性检查」与「消费即焚」两个阶段
2. **世代漂移判定**：当 client 端检测到 preset 版本与服务端不一致时，标记为 `stale-preview` 并拒绝安装，引导用户重新执行「添加源」流程

> **一致性验证**：对端可在其 ADR-0532 正文中检查 `stale-preview` 语义的存在与否，作为验证 RFC 落地情况的参考依据。

## 3. payload 契约 JSON Schema

```json
{
  "$schema": "https://json-schema.org/draft-07/schema#",
  "title": "sanbao-preset-catalog-v1",
  "type": "object",
  "required": ["experts", "skills", "workflowStages", "version"],
  "type": "object",
  "properties": {
    "version": {
      "type": "string",
      "description": " RFC 版本号，建议 v1.0.0"
    },
    "experts": {
      "type": "array",
      "items": {
        "type": "object",
        "properties": {
          "id": { "type": "string", "pattern": "^AGT-\\d{3}$|^MGT-\\d{3}$" },
          "alias": { "type": "string" },
          "title": { "type": "string" },
          "mission": { "type": "string" },
          "principle": { "type": "string" }
        },
        "required": ["id"]
      }
    },
    "skills": {
      "type": "array",
      "items": {
        "type": "object",
        "properties": {
          "id": { "type": "string", "pattern": "^[a-z0-9][a-z0-9-]{0,62}$" },
          "title": { "type": "string" },
          "description": { "type": "string" },
          "category": { "type": "string" },
          "presetUrl": { "type": "string", "format": "uri" },
          "expertBundleUrl": { "type": "string", "format": "uri" }
        },
        "required": ["id", "title"]
      }
    },
    "workflowStages": {
      "type": "array",
      "items": {
        "type": "object",
        "properties": {
          "stageId": { "type": "string" },
          "stageName": { "type": "string" },
          "targetSkills": { "type": "array", "items": { "type": "string" } },
          "enterConditions": { "type": "array", "items": { "type": "string" } },
          "handoffConditions": { "type": "array", "items": { "type": "string" } }
        },
        "required": ["stageId", "stageName", "targetSkills"]
      }
    },
    "min_sanbao_version": {
      "type": "string"
    },
    "changelog": {
      "type": "array",
      "items": {
        "type": "object",
        "properties": {
          "version": { "type": "string" },
          "notes": { "type": "string" }
        }
      }
    }
  },
  "additionalProperties": false
}
```

## 4. 迁移分阶段

| 阶段 | 目标 | 操作 | 对端状态 |
|---|---|---|---|
| **阶段一**（当前） | 只读展示 | preset 在市场页展示，不可安装；客户端 `api/market/v1/presets.json` 仅作浏览 | `design_only`，`productionAuthorized: false` |
| **阶段二** | 有限安装 | 客户端可单条安装 preset；`api/market/v1/experts/{id}/bundle.json` 返回技能列表；`api/market/v1/check-updates` 返回变更摘要 | 需对端 PR/ADR 支持有限安装 |
| **阶段三** | 全套装载 | 所有 preset 进入 skills/ 并激活；客户端 `api/market/v1/check-updates` 返回完整变更列表 | 需对端完成阶段二后进入 |

## 5. 失败/世代漂移语义

- **`stale-preview`**：当客户端检测到 preset 版本与服务端不一致时，拒绝安装并标记 `stale-preview`，引导用户重新执行「添加源」流程
- **`preset_expired`**：当 preset 所属的 `workflows.json` 版本低于阈值（如低于 v1.0.0）时，弹出迁移提示，建议升级至最新版

## 6. 本期不做

- ❌ 不建对端分支 / PR / ADR（本期仅落盘 RFC 文档，等待对端窗口）
- ❌ 直接推送 preset 安装能力（需对端支持有限安装后再推）
- ❌ 修改 `presets/experts/` 或 `presets/workflows.json` 结构（仅做文档层面的定义）

## 6. 与既有 RFC/ADR 的关联

- **ADR-0517**：`presetUrl` 字段对齐 `ADR-0517 D5`「条目必须携带安装载荷」
- **ADR-0532**：`stale-preview` 语义对齐 `ADR-0532` 两阶段一次性 `previewId` 预检
- **Spec #38**：正文 W4 工程包的组成部分

## 7. 开放问题（需用户/对端裁决）

1. 对端是否计划在下个窗口接受 PR / ADR？
2. 阶段二“有限安装”的具体实现细节（安装单条 preset 的 UI 交互、依赖警告文案）？
3. `workflowStages` JSON Schema 的具体字段取值范围（如 `enterConditions` 的取值枚举）？

---

*本 RFC 为草稿状态，未向 `zjgulai/Sanbao` 仓库提交 PR / ADR。本期工作在 `sage_workflow` 内部闭环完成，等待对端窗口后正式提交。*