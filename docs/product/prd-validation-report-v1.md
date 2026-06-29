---
title: PRD 交叉验证报告 — 可落地执行性评估
doc_type: validation
module: lute-starlink
topic: prd-verification
status: draft
created: 2026-06-28
source: ai
---

# 路特星链 PRD v1.0 交叉验证报告

## 验证结论

**总体评估**: ✅ 可落地执行。PRD 中所有 API 端点对应的数据源均存在于项目中。MVP (Phase 1) 可在 2 周内完成前端骨架 + 数据读取层。发现 5 处数据不一致和 3 个需要决策的阻塞问题。

---

## 一、数据源验证

### 1.1 核心数据文件存在性与可解析性

| PRD 引用的数据 | 实际路径 | 存在 | 可解析 | 备注 |
|---------------|---------|------|--------|------|
| CSV 主表 | `layout/skills_structure.csv` | ✅ | ✅ | 14 列, 81 行数据 |
| YAML 主索引 | `layout/skills_master_index.yaml` | ✅ | ✅ | 包含 name/dir/domain/tech_type/capability/complexity/related_skills |
| 路由规则 | `layout/routing_rules.yaml` | ✅ | ✅ | 48 条规则, 3 域 (CBEC/ECOMMERCE/KE), 含 Hub 接口定义 |
| 图谱节点 | `layout/graph-testing/graph-node-map.csv` | ✅ | ✅ | 71 节点, 4 图谱 |
| 图谱边 | `layout/graph-testing/graph-edge-map-normalized.csv` | ✅ | ✅ | 84 条边 |
| SKILL.md | `skills/*/SKILL.md` | ✅ | ✅ | 81 个, YAML frontmatter 格式统一 |
| 评估报告 | `docs/skill-doctor-batch-report-current.md` | ✅ | ✅ | 78 Skill 评分, 当前全 0 问题 |

### 1.2 发现的数据库不一致

```
DISCREPANCY #1: Graph Code 与 Skill 目录名不一致 (P2)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
文件: layout/graph-testing/graph-node-map.csv, line 16
  code: BSG
  skill: bm-seo-geo-optimizer  ← 但实际目录名为 seo-geo-optimizer
  source_file: skills/CBEC_CROSS_BORDER_SKILLS_GRAPH.md

影响: 用 code 解析 Skill 名时会找不到对应目录.
修复: 用 master_index 做 code→dir 映射, 或使用 CSV 中的 source_file 列.

DISCREPANCY #2: Graph Code 命名冲突 (P3)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
文件: graph-node-map.csv
  code: SCM → skill: so-amazon-competitor-monitor (销售运营)
  但 scm- 前缀在命名规范中代表 "供应链管理"

影响: code 字母不够直观, 新开发者会困惑.
修复: 维护 code→skill_dir 映射字典, 前端用 dir 而非 code.

DISCREPANCY #3: 文件名不一致 (P3)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
graph-node-map.csv: scm-supplier-evaluation
实际目录名: scm-supplier-evaluator

影响: 直接拼接路径会 404.
修复: 统一使用 master_index 中的 dir 字段做路径映射.

DISCREPANCY #4: CSV input/output 列为空白 (P1)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
layout/skills_structure.csv 中：
- 约 60% 的行的 input 列为空或为纯空格
- 约 50% 的行的 output 列为空或为纯空格
- 数据格式不统一 (有的是 markdown 代码块格式, 有的是纯文本)

影响: Skill Card 的 input/output 区域对大多数 Skill 无法渲染.
修复: 
  a) 短期: 对空 input/output 显示 "详情见 Skill 详情页"
  b) 长期: 补齐 CSV 数据 (需要人工或 AI 补全)

DISCREPANCY #5: 实际 Skill 数量偏差异 (P3)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
CSV: 81 行 (不含 incubating skill)
master_index: 81 个
graph-node-map: 71 个 (仅四图谱内的 Skill)
under_review_skill: 1 个 (lute-skills-security-validator)

差异: 10 个 Skill 未编入图谱 (可能不需要, 或是独立 Skill)
影响: PRD 中 "71 节点" 和 "81 Skills" 需区分说明.
```

---

## 二、PRD 可行性分析

### 2.1 Phase 1 (Week 1-2): 可视化与索引

| 需求 | 数据就绪 | 实现风险 | 评估 |
|------|---------|---------|------|
| 首页 Hero + 统计数据 | ✅ 需聚合计算 | 低 | ✅ 可执行 |
| 角色 Tab (4 Tabs) | ✅ 硬编码链路 + CSV 数据 | 低 | ✅ 可执行 |
| 六域能力卡片 | ✅ CSV business_domain 聚合 | 低 | ✅ 可执行 |
| 星链广场 Skill 列表 | ✅ CSV 完整数据 | 中 (input/output 为空) | ⚠️ 需处理空值 |
| 搜索 + 多维筛选 | ✅ 前端 fuse.js | 低 | ✅ 可执行 |
| Skill 详情页 | ✅ SKILL.md frontmatter | 低 | ✅ 可执行 |
| Hub 专区 | ✅ tech_type = 'Orchestrator' 过滤 | 低 | ✅ 可执行 |

### 2.2 Phase 2 (Week 3-4): 工作流与图谱

| 需求 | 数据就绪 | 实现风险 | 评估 |
|------|---------|---------|------|
| 四条链路入口卡片 | ✅ 硬编码 + 路由规则 | 低 | ✅ 可执行 |
| 链路流程图 (React Flow) | ✅ routing_rules + graph-edge | 中 (需处理 code→dir 映射) | ⚠️ 需映射层 |
| 知识图谱 (D3) | ✅ graph-node-map + graph-edge-map | 中 | ⚠️ 需映射层 |
| 诊断中心 | ✅ 历史评估报告 | 中 (实时评估需调用 eval) | ⚠️ 建议 MVP 用静态数据 |
| 路线图 + 生态报告 | ✅ 硬编码 + 聚合数据 | 低 | ✅ 可执行 |

### 2.3 Phase 3 (Week 5-6): 持久化

| 需求 | 数据就绪 | 实现风险 | 评估 |
|------|---------|---------|------|
| Workspace 模型 | ❌ 需新建数据库 | 中 | ⚠️ 需 DB 方案决策 |
| 文件上传 | ❌ 需实现 | 低 | ✅ 可执行 |
| 工作流执行 | ❌ 无 SkillRunner | 高 | ❌ 需执行引擎 |

---

## 三、阻塞决策 (已解决 2026-06-28)

### 问题 1: SkillRunner 执行引擎的范围 ✅ 已决定

**决定**: 选 A。MVP 不做执行, 工作流只展示链路和输入要求, 定位为"可视化 + 路由推荐 + 文档系统"。预设 B 的接口 (报告骨架生成), Phase 2 再开发执行引擎。

### 问题 2: 数据库选型 ✅ 已决定

**决定**: 选 A。SQLite for MVP, 用 SQLAlchemy 2.0 ORM 保证可平滑迁移至 PostgreSQL。

### 问题 3: Graph Code 别名系统 ✅ 已决定

**决定**: 建运行时映射字典, 将 graph code 映射到实际 Skill 目录名, 不修改源 CSV。未来 master_index 可增加 graph_code 字段。

---

## 四、组件状态覆盖检查

### 4.1 Skill Card 组件状态

| 状态 | 触发条件 | 实现 |
|------|---------|------|
| 正常 | 有完整数据 | ✅ |
| 加载中 | API 请求中 | ✅ Skeleton 组件 |
| 空结果 | 搜索无匹配 | ✅ EmptyState 组件 |
| 部分数据缺失 | input/output 为空 | ⚠️ 见 DISCREPANCY #4, 需隐藏对应区域 |
| API 错误 | 后端异常 | ✅ Error 边界 |
| 长文本截断 | description > 200 字 | ✅ CSS line-clamp |

### 4.2 工作流链路图状态

| 状态 | 触发条件 | 实现 |
|------|---------|------|
| 正常 | 有节点+边数据 | ✅ |
| 无数据 | 链路未定义 | ✅ EmptyState |
| 单节点 | 只有 1 个 Skill 的链路 | ✅ 显示节点描述 |
| 循环依赖 | graph 有环 | ⚠️ 需要 dagre 检测 + 警告提示 |
| 节点缺失 | 路由指向不存在的 Skill | ⚠️ 显示灰色"不可用"节点 |

### 4.3 知识图谱状态

| 状态 | 触发条件 | 实现 |
|------|---------|------|
| 首次加载 | 渲染 71 节点 | ✅ force simulation |
| 筛选后 | 子图 (如 15 节点) | ✅ 重新布局 |
| 无匹配节点 | 筛选条件太严格 | ✅ EmptyState |
| 节点 hover | 鼠标悬停 | ✅ 高亮出入度邻接 |
| 节点 click | 选中 | ✅ 详情面板展示 |
| 图谱过大 | 未来 > 200 节点 | ⚠️ 需切 Canvas 渲染 |

---

## 五、前端实现建议

### 5.1 数据流设计

```
CSV/YAML files (layout/)
  ↓ Python (FastAPI)
  ↓ 解析 + 规范化 + 聚合
  ↓ JSON API
  ↓ React Query (SWR/stale-while-revalidate)
  ↓ Zustand store (global filters)
  ↓ Components
```

不需要客户端直接读 CSV——全部通过 API。

### 5.2 关键实现模式

**搜索实现**: fuse.js 前端模糊搜索 (81 条数据够快), 防抖 300ms。

**图谱渲染**: D3.js forceSimulation, 节点用 `<g>` + `<circle>` + `<text>`, 71 节点可选 DOM 渲染。

**流程图渲染**: React Flow, 自定义节点 6 种类型 (参考 PRD §5.3.2)。

**筛选持久化**: URL search params (`?domain=跨境电商&complexity=standard`), 支持链接分享。

### 5.3 性能预估

| 页面 | 数据量 | 首屏时间目标 |
|------|--------|------------|
| 首页 | ~10KB JSON | < 500ms |
| 星链广场 | ~50KB JSON (81 skills) | < 800ms |
| 流程图 | ~15KB JSON | < 1s (含 React Flow 初始化) |
| 知识图谱 | ~30KB JSON | < 1.5s (含 D3 force) |

---

## 六、总结

### 已验证可执行的部分 (85%)

- 所有数据源存在且可解析
- API 设计对应真实数据字段
- 前端组件有明确的实现路径
- 静态页面 (首页/路线图/生态报告) 数据就绪

### 需要补齐的差距 (10%)

- input/output 字段在 CSV 中大面积空白 → 前端优雅降级
- Graph code 与目录名不一致 → 需映射层

### 需要决策的阻塞项 (5%)

- SkillRunner 执行引擎范围 (P0)
- 数据库选型 (P1)
- Graph code 别名系统 (P2)

---

**验证人**: AI Agent | **验证日期**: 2026-06-28 | **结论**: 可落地执行, 需确认 3 个决策点后进入开发
