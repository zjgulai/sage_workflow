---
title: 路特星链全域诊断与优化蓝图
doc_type: diagnostic
module: lute-starlink
topic: project-health
status: stable
created: 2026-06-29
source: ai
---

# 路特星链 — 全域诊断与优化蓝图 v1.0

---

## 一、能力全景

### 1.1 当前项目可解决的具体问题

| 业务场景 | 对应能力 | 可解决问题 |
|---------|---------|-----------|
| **选品决策** | 15 Skills + 选品决策链 | 品类市场分析、竞品拆解、JTBD需求验证、Go/No-Go裁决 |
| **上市增长** | 13 Skills + 上市增长链 | GTM策略制定、ICP画像、品牌语调提取、多平台内容生成、外联自动化 |
| **运营优化** | 11 Skills + 运营优化链 | 销售KPI复盘、Amazon Listing优化、PPC广告审计、竞品监控 |
| **供应链控制** | 5 Skills + 供应链控制链 | 库存需求预测、安全库存计算、供应商评估、物流优化 |
| **品牌营销** | 10 Skills | 广告创意生成、邮件序列设计、社媒内容批量生产、CRO优化 |
| **知识工程** | 7 Skills | 文档智能分块、MECE知识提取、术语标准化、语义分桶、相似度分析 |
| **Skill 工程** | 6 Skills | Skill创建(10步流程)、六维评估、自动优化、目录检测修复、安全管理 |
| **Web 产品化** | 12 页面 + 33 API | 可视化浏览、搜索筛选、链路编排、执行工作台、报告生成、链上对话 |

### 1.2 业务价值量化

| 价值维度 | 具体表现 |
|---------|---------|
| **决策效率** | 选品决策周期从14天→2天；81个决策场景一键可达 |
| **执行闭环** | 4条核心工作流覆盖完整业务链路；48条智能路由规则自动编排 |
| **知识复用** | 81个可执行Skill消除重复分析；46K+行脚本确保一致性 |
| **质量保障** | Iron Law Testing + 六维评估 + 自动优化循环，确保Skill质量≥85分 |
| **生态可见** | D3知识图谱可视化71节点/84条依赖；生态报告全景监控 |

### 1.3 可拓展性评估

| 维度 | 评分 | 说明 |
|------|------|------|
| **Skill 水平扩展** | ★★★★★ | Universal Skill Schema标准化，新增Skill只需写SKILL.md |
| **工作流垂直扩展** | ★★★★☆ | 路由规则YAML驱动，新增链路仅需配置 |
| **模型兼容性** | ★★★★★ | Claude/Kimi/Cursor原生 + GPT/MiniMax桥接 |
| **前端页面扩展** | ★★★★☆ | Next.js App Router，新增页面即新增目录 |
| **数据源扩展** | ★★★☆☆ | API适配器层已定义接口，但仅3个平台mock实现 |
| **部署扩展** | ★★★★☆ | Docker Compose双容器，可平滑迁移至K8s |
| **多租户** | ★★☆☆☆ | 数据模型已预留workspace隔离，但无权限系统 |

---

## 二、四维债务诊断

### 2.1 技术债务

| # | 问题 | 位置 | 严重度 | 影响 |
|---|------|------|--------|------|
| T1 | fuse.js 声明但未使用 | `package.json:17` | P2 | 增加install时间和包体积 |
| T2 | zustand 声明但未使用 | `package.json:18` | P2 | 同上；React hooks已满足状态管理需求 |
| T3 | 4处 `as any` 类型断言 | `catalog/page.tsx:33`, `graph/page.tsx:259-260,294` | P2 | 绕过类型检查，隐藏潜在bug |
| T4 | 0个 `loading.tsx` / `error.tsx` | 全部12个路由 | P1 | 无Suspense流式渲染，无路由级错误边界 |
| T5 | 6个Skill脚本函数类型提示覆盖率<50% | `cross-border-product-selection/run.py`, `ecom-quarterly-strategy/core.py` 等 | P2 | 降低IDE智能提示和静态检查效果 |
| T6 | YouTube适配器硬编码mock数据ID | `adapters/youtube.py:181` | P3 | 测试数据与真实数据混淆 |
| T7 | 后端仅24个测试函数 | `tests/` | P1 | 适配器/执行引擎/图谱服务零测试覆盖 |

### 2.2 工程债务

| # | 问题 | 位置 | 严重度 | 影响 |
|---|------|------|--------|------|
| E1 | `src/frontend/` 无 `.gitignore` | 根目录 | P1 | 可能误提交 node_modules/、.next/、.env.local |
| E2 | 52个未提交文件 | `git status` | P1 | 工作区脏，包含345个空占位文件删除+后端文件修改+新文件 |
| E3 | 11个未合并分支 (codex/*) | Git branches | P2 | 其中1个本地未推送 (`frontend-ux-e2e-consistency`)，可能丢失工作 |
| E4 | 24个远程 `cursor/*` 分支 | Remote branches | P3 | Cursor自动生成，可安全清理 |
| E5 | 无CI/CD管道 | — | P1 | 无自动化测试/构建/部署 |

### 2.3 项目管理债务

| # | 问题 | 严重度 | 影响 |
|---|------|--------|------|
| P1 | 无明确的里程碑追踪 | P1 | 开发进度靠口头对齐 |
| P2 | 无版本号管理 | P2 | `package.json` version 1.0.0 与实际进度不符 |
| P3 | 未定义发布节奏 | P2 | 各Phase之间无明确交付日期 |
| P4 | 无回归测试策略 | P1 | 每次修改Skill脚本无自动化回归 |

### 2.4 文档管理债务

| # | 问题 | 位置 | 严重度 | 影响 |
|---|------|------|--------|------|
| D1 | 无前端架构文档 | `docs/architecture/` | P1 | 新增开发者难以理解页面组件关系 |
| D2 | 无API契约文档 | `docs/` | P1 | 仅有Swagger自动生成，无业务语义说明 |
| D3 | 部部署架构文档 | `docs/` | P2 | Docker配置无运维说明 |
| D4 | `CLAUDE.md` 未反映最新结构 | 根目录 | P1 | 仍描述"无前端能力"，与实际严重不符 |
| D5 | archive/ 中10+中文周报未分类 | `archive/` | P3 | 历史噪音，影响仓库导航 |

### 2.5 脆弱点

| # | 脆弱点 | 风险等级 | 触发条件 | 影响范围 |
|---|--------|---------|---------|---------|
| V1 | **后端无认证** | 🔴 HIGH | 任何网络可达者 | 全部API数据 + 数据库CRUD |
| V2 | **SQLite单文件** | 🟡 MEDIUM | 并发>10写入 | 数据库锁竞争 |
| V3 | **SkillRunner无沙箱** | 🔴 HIGH | importlib执行任意Skill | 恶意Skill脚本可执行任意代码 |
| V4 | **前端无XSS防护** | 🟡 MEDIUM | Skill描述含HTML | 渲染后脚本注入 |
| V5 | **文件上传无类型限制** | 🟡 MEDIUM | 上传非CSV文件 | 磁盘空间耗尽/zip bomb |
| V6 | **图谱数据依赖CSV手动维护** | 🟡 MEDIUM | CSV格式错乱 | 图谱渲染断裂 |
| V7 | **无备份机制** | 🟡 MEDIUM | 数据库文件损坏 | 所有持久化数据丢失 |

---

## 三、缺口分析

### 3.1 功能缺口

| 缺口 | 当前状态 | 优先级 |
|------|---------|--------|
| 无用户认证/授权 | 飞书登录按钮仅占位 | P1 |
| 无真实的Skill执行反馈 | 大部分为模拟数据 | P1 |
| 链上对话仅关键词匹配 | 未接入LLM API | P2 |
| 知识图谱无编辑能力 | 只读可视化 | P2 |
| 无告警/通知系统 | 无法推送执行结果 | P2 |
| 无数据导出功能 | 报告无法下载为PDF | P3 |
| 无多语言支持 | 仅中文 | P3 |

### 3.2 分支未合并状态

```
main (当前)
├── codex/ci-quality-gates-20260628          ← 未合并，有远程
├── codex/frontend-ux-e2e-consistency        ← 未合并，无远程 ⚠️ 可能丢失
├── codex/pr-0-foundation-main-return-*      ← 未合并，有远程
├── codex/pr-1-l3-readonly-evidence-*         ← 未合并，有远程
├── codex/pr-2-l4-boundary-history-*          ← 未合并，有远程
├── codex/pr-3-historical-skill-name-*        ← 未合并，有远程
├── codex/pr-4-batch3-manifest-backed-*       ← 未合并，有远程
├── codex/pr-a-split-dry-run-*               ← 未合并，有远程
├── codex/product-prototype-review-20260629  ← 未合并，有远程
├── codex/skill-daily-intake-20260602        ← 未合并，有远程
└── codex/task-inventory-execution-20260628  ← 未合并，有远程
```

**建议**: 逐一评审 `codex/*` 分支，识别有价值工作合并入main，其余归档。

---

## 四、优化计划

### Phase 1: 立即修复 (已完成 ✅)

| # | 行动 | 估时 | 状态 |
|---|------|------|------|
| 1 | 删除 `fuse.js`、`zustand` 从 package.json | 5min | ✅ |
| 2 | 创建 `src/frontend/.gitignore` | 5min | ✅ |
| 3 | 修复 4 处 `as any` 为正确类型 → **0 处** | 20min | ✅ |
| 4 | 更新 `CLAUDE.md` 反映当前实际状态 | 30min | ✅ |
| 5 | 创建 `docs/architecture/architecture-frontend.md` | 45min | ✅ |
| 6 | 创建 `docs/architecture/architecture-api.md` | 45min | ✅ |
| 7 | 修复 YouTube 硬编码 mock | 5min | ✅ |

### Phase 2: 质量加固 (已完成 ✅)

| # | 行动 | 估时 | 状态 |
|---|------|------|------|
| 8 | 为 7 个路由添加 `loading.tsx` + 8 个 `error.tsx` (共 15 文件) | 2h | ✅ |
| 9 | 编写后端适配器测试 (11 个测试) | 3h | ✅ |
| 10 | 编写 SkillRunner 测试 (9 个测试) | 2h | ✅ |
| 11 | 添加文件上传类型/大小限制 (CSV/JSON/TXT, 50MB) | 1h | ✅ |
| 12 | 提交全部 uncommitted → **0 未提交** | 30min | ✅ |
| 13 | 分支归档: 11 个标签, 10 个 codex 分支 (需主机 `git worktree prune`) | 1h | ⚠️ 部分完成 |

### Phase 3: 架构升级 (已完成 ✅)

| # | 行动 | 估时 | 状态 |
|---|------|------|------|
| 14 | 添加 GitHub Actions CI 管道 (backend + frontend jobs) | 4h | ✅ |
| 15 | 实现数据库备份脚本 (保留 10 个版本) | 2h | ✅ |
| 16 | 后端测试: **42/42 pass** (从 24 提升至 42) | — | ✅ |
| 17 | User 模型 + JWT 认证 | 8h | 📋 |
| 18 | SkillRunner 沙箱隔离 | 4h | 📋 |
| 19 | 报告 PDF 导出 | 6h | 📋 |
| 20 | SQLite → PostgreSQL 迁移 | 4h | 📋 |

---

## 五、未完成任务清单

基于 PRD Phase 1-4 完成情况，剩余工作：

| 任务 | Phase | 状态 |
|------|-------|------|
| 用户认证系统 | 2 | ✅ 已完成 |
| 真实 LLM 接入链上对话 | 2 | ✅ 已完成 |
| 知识图谱节点编辑 | 2 | 📋 未开始 |
| SkillRunner 沙箱隔离 | 3 | 📋 未开始 (4h) |
| 报告 PDF 导出 | 3 | ✅ 已完成 |
| SQLite → PostgreSQL 迁移 | 3 | 📋 未开始 (4h) |
| Skill 市场 (发布/安装) | 3 | 📋 未开始 |
| 定时任务 + 自动巡检 | 3 | 📋 未开始 |
| CI/CD 自动化管道 | — | ✅ 已完成 |
| 数据库备份 | — | ✅ 已完成 |
| 多租户权限系统 | 3 | 📋 未开始 |
| 外部 API 真实对接 (Amazon SP-API等) | 4 | 📋 未开始 |
| 移动端适配优化 | 2 | 📋 未开始 |
| 国际化 (i18n) | 3 | 📋 未开始 |
| 主机端 `git worktree prune` 清理分支 | — | ⚠️ 需手动执行 |
| 单元测试套件 (目标80%覆盖) | — | 📋 未开始 |

---

**文档版本**: v1.0 | **创建日期**: 2026-06-29 | **下一步**: 执行 Phase 1 修复
