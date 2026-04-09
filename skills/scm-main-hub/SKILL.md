---
name: scm-main-hub
description: |
  中文版供应链智能体矩阵主协调器。整合库存预测专家、供应商评估专家、物流路线专家三个角色，覆盖补货决策、供应商准入、物流优化核心场景。
  使用当用户需要进行供应链管理、库存预测、供应商评估、物流优化或多角色协作时。
  触发关键词：供应链管理、供应链智能体、库存预测、供应商评估、物流优化、scm
version: "2.0.0"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge", notes: "中文优化可用" }
source:
  github: "https://github.com/jnMetaCode/agency-agents-zh"
  author: "jnMetaCode"
ecommerce_domain:
  - 供应链管理
business_scenarios:
  - 供应链整体规划
  - 多角色协作流程
  - 库存-采购-物流一体化
input_requirements:
  - 供应链各环节数据
  - 业务目标与约束
  - 协作角色需求
output_deliverables:
  - 供应链整合方案
  - 子Skill调用建议
  - 协作工作流编排
---

## 简介

`scm-main-hub` 是中文版供应链智能体矩阵的主协调器，负责统筹以下3个供应链专家角色：

| 角色 | Skill | 核心职责 | 触发场景 |
|------|-------|---------|---------|
| 库存预测专家 | [scm-inventory-forecaster](./scm-inventory-forecaster) | 需求预测、安全库存、补货规划 | 库存预警、补货决策、大促备货 |
| 供应商评估专家 | [scm-supplier-evaluator](./scm-supplier-evaluator) | 1688调查、验厂评估、准入决策 | 新供应商准入、供应商复审、风险排雷 |
| 物流路线专家 | [scm-logistics-optimizer](./scm-logistics-optimizer) | 路径优化、成本测算、承运商选择 | 物流降本、运输方案、跨境物流 |

## 协作工作流程

```
销售数据 → [库存预测专家] → 补货需求
                              ↓
                    [供应商评估专家] → 候选供应商
                              ↓
                    采购决策 → [物流路线专家] → 配送方案
```

## 典型应用场景

| 场景 | 涉及角色 | 协作流程 |
|------|---------|---------|
| 日常补货 | 库存预测专家 | 预测 → 补货建议 |
| 新供应商准入 | 供应商评估专家 | 背景调查 → 验厂 → 准入决策 |
| 大促备货 | 库存 + 供应商 | 备货规划 → 供应商产能确认 → 分批到货 |
| 物流降本 | 物流路线专家 | 路线分析 → 承运商谈判 → 方案实施 |
| 供应链风险评估 | 三角色联动 | 库存风险 → 供应商风险 → 物流风险评估 |
| 新品上市供应链搭建 | 全角色 | 预测 → 供应商开发 → 物流方案 |

## 使用方式

### 方式一：直接调用专家角色
当需求明确时，直接调用具体专家：

```
# 库存预测
使用 scm-inventory-forecaster: 历史销售数据 + 补货周期

# 供应商评估
使用 scm-supplier-evaluator: 1688店铺链接

# 物流优化
使用 scm-logistics-optimizer: 发货地 + 目的地 + 货物信息
```

### 方式二：协调器智能路由
当需求复杂或多角色协作时，通过主协调器：

```
我要为新品搭建供应链
→ 协调器分析需求
→ 建议调用 库存预测 + 供应商评估 + 物流优化
→ 输出整合方案
```

## 完整协作工作流示例

### 场景：大促备货全流程

**Step 1: 库存预测专家**
- 输入：历史大促数据 + 本次目标
- 输出：分SKU备货建议 + 分批到货计划

**Step 2: 供应商评估专家**
- 输入：现有供应商产能评估 + 备选供应商
- 输出：产能缺口识别 + 新供应商准入评估

**Step 3: 物流路线专家**
- 输入：到货时间要求 + 仓库分布
- 输出：最优入库方案 + 应急物流预案

## 与Odoo ERP集成

本Skill矩阵可与Odoo ERP三Agent协同工作流配合：

```
Odoo ERP Agent          scm-main-hub Agent
─────────────────────────────────────────────
inventory_analyst  ←→  scm-inventory-forecaster
procurement        ←→  scm-supplier-evaluator
approval           ←→  scm-logistics-optimizer
```

## 注意事项

1. **数据接口**: 角色模板需要团队自备数据接口与流程边界
2. **1688数据**: 供应商评估依赖1688公开数据，深度尽调需人工补充
3. **法务边界**: 供应商评估不能替代正式法务审核
4. **预测局限**: 库存预测基于历史数据，突发事件需人工调整
5. **权限控制**: 涉及采购决策建议，需设置人工确认节点
