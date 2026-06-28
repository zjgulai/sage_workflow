---
title: Skill 重复与弃用建议
doc_type: knowledge
module: skills-governance
topic: skill-deprecation
status: stable
created: 2026-05-31
updated: 2026-06-28
owner: self
source: human+ai
---

# Skill 重复与弃用建议（Deprecation Plan）

> 本文档列出当前仓库中**疑似重复或重叠**的 Skill，并给出建议处理方式。
> 不直接删除文件，由人工 review 后再合并/移动到 `archive/`。

## 判定方法

- 名称语义相似且同前缀
- description 覆盖的能力高度重叠
- 一方为简短英文模板占位，另一方为完整中文实现 → 通常是开发过程中的脚手架遗留

## 重复清单

### 1. SCM 供应商评估（合并保留 `scm-supplier-evaluator`）

| 路径 | 状态 | 说明 |
|------|------|------|
| `skills/scm-supplier-evaluator/` | ✅ 保留 | 中文完整版，含 1688 调查/验厂/准入决策；声明 `parent_skill: scm-main-hub` |
| `archive/2026-06/scm-supplier-evaluation/` | 已归档 | 英文模板占位（短 description），已由 `scm-supplier-evaluator` 承接活跃能力 |

**状态**：2026-06-15 已在 PR-3 迁移到 `archive/2026-06/`，活跃 catalog 不再登记该旧名。

### 2. SCM 库存预测（合并保留 `scm-inventory-forecaster`）

| 路径 | 状态 | 说明 |
|------|------|------|
| `skills/scm-inventory-forecaster/` | ✅ 保留 | 中文完整版，含安全库存/补货/大促备货 |
| `archive/2026-06/scm-inventory-forecast-expert/` | 已归档 | 英文模板占位，已由 `scm-inventory-forecaster` 承接活跃能力 |

### 3. SEO/GEO 优化（合并保留 `seo-geo-optimizer`）

| 路径 | 状态 | 说明 |
|------|------|------|
| `skills/seo-geo-optimizer/` | ✅ 保留 | v2.0.0 解耦版，含多平台适配器 |
| `archive/2026-06/bm-seo-geo-optimizer/` | 已归档 | v1.0.0 英文模板占位，已由 `seo-geo-optimizer` 承接活跃能力 |

### 4. SCM 物流跟踪/优化（双 Skill 保留）

| 路径 | 状态 | 说明 |
|------|------|------|
| `skills/scm-logistics-tracker/` | ✅ 保留 | 负责运单状态、轨迹历史、ETA 和异常可视化，不做路线/成本方案设计 |
| `skills/scm-logistics-optimizer/` | ✅ 保留 | 负责路线规划、成本时效权衡、承运商选择与关务方案，不做持续追踪 |

**结论**：两者不合并。

- `tracker` 是执行态视角：输入是单号、承运商、在途节点，输出是状态、轨迹、异常和 ETA。
- `optimizer` 是规划态视角：输入是路线、货物、预算、SLA，输出是物流方案、成本测算和承运商决策。
- 它们时间尺度、输入结构、交付物都不同，合并会让路由语义变模糊。

### 5. CBEC 与 SO/MKT/SEO 的 Amazon Listing（双 Skill 保留）

| 路径 | 状态 | 说明 |
|------|------|------|
| `skills/cbec-amazon-listing-expert/` | ✅ 保留 | 私有业务上下文版；默认结合品牌/品类语境与决策中断点框架 |
| `skills/so-amazon-listing-optimizer/` | ✅ 保留 | 通用 Amazon Listing 优化模板；跨品牌、跨类目复用 |

**结论**：两者共存，不合并。

- `cbec-*` 负责带私有上下文的高转化说服链设计，适合已有品牌语境、竞品名单、人群切片和品类偏好的场景。
- `so-*` 负责公开可复用的通用 Listing 优化，不绑定品牌，不假设私有背景材料。
- 当任务只是“把 Listing 写好”，且没有品牌私有背景，路由到 `so-amazon-listing-optimizer`；当任务需要结合品牌策略与品类叙事，路由到 `cbec-amazon-listing-expert`。

### 6. 第三方工具绑定命名（已完成重命名）

| 路径 | 状态 | 说明 |
|------|------|------|
| `skills/cbec-product-data-analyzer/` | ✅ 保留 | 通用产品数据分析名，支持 Jungle Scout / Helium 10 / Sorftime / CSV 等数据源 |
| `archive/2026-06/cbec-jungle-scout-analyzer/` | 已归档 | 旧名过度绑定第三方工具，已保留历史资产 |

**结论**：Skill 名称表达能力，不表达数据供应商。具体工具适配写在 description 与 `references/` 中。

**状态**：2026-06-15 已恢复 `cbec-product-data-analyzer`，并将 `cbec-jungle-scout-analyzer` 迁移到 `archive/2026-06/`。

## 处理流程（建议）

1. **归档而非删除**：创建月份归档目录，把建议归档的 Skill 移入
2. **更新引用**：检查 `layout/skills_master_index.yaml`、`layout/routing_rules.yaml` 中是否引用了被归档的 Skill
3. **同步 CSV**：归档后运行 `python3 layout/scripts/sync_skills.py`，确认 CSV 行数减少
4. **README 更新**：已把 `layout/README.md` 的 Skills 总数同步为当前最终数字

## 命名规范建议（防止再次出现重复）

为避免未来再次出现 `scm-x-evaluator` 与 `scm-x-evaluation` 并存：

- 新 Skill 命名前先 `grep` 现有 Skills 目录
- 同义后缀只允许一个：`-evaluator` / `-analyzer` / `-optimizer` / `-tracker` / `-monitor` / `-generator`
- 避免再用 `-expert` / `-evaluation` / `-tracking` / `-optimization` 这种动词/名词模糊形式

## 待办

- [x] 完成本轮人工 review，并确认第二批边界项保留策略
- [x] 执行第一批归档移动
- [x] 同步第一批 master_index 与 CSV
- [x] 完成剩余命名修复与索引收口
- [x] 2026-06-15 校正历史命名状态口径：上述 4 个历史命名项当时仍需后续迁移，不得提前标记为已归档
- [x] 在独立迁移 PR 中处理 `bm-seo-geo-optimizer`、`scm-inventory-forecast-expert`、`scm-supplier-evaluation`
- [x] 先恢复或创建 `cbec-product-data-analyzer`，再处理 `cbec-jungle-scout-analyzer`
- [x] 2026-06-28 复核 `workflow-historical-skill-name-governance-data-stable.json`：`open_action_count=0`，历史命名治理当前无开放动作
