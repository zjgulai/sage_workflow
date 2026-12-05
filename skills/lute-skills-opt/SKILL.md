---
name: lute-skills-opt
description: |
  读取 lute-skills-eval 生成的结构化评估报告，执行自动修复和人机协作优化。
  当用户说"优化 skill"、"改进 skill"、"修复 skill 问题"、
  "根据评估报告优化"、"提升 skill 评分"时使用。
  触发词：优化 skill、改进 skill、修复 skill、skill 优化、
  skill 提升、skill 重构、执行优化、
  批量修复、问题清单执行、评分验证、description 路由导向改写、
  触发器优化、eval 报告驱动修复。
  不适用：质量评分与结构化评估报告生成（→ lute-skills-eval）；
  本 skill 只执行评估报告中的修复项，不做评分。
version: "2.0.0"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  cursor: { status: "native" }
  kimi: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
---

# Lute Skills Opt - Skill 优化师 (Schema 标准版)

读取 `lute-skills-eval` 生成的结构化 YAML 评估报告，通过**自动修复 + 人机协作**方式执行优化，输出优化后的 Skill。

## 何时使用 / When to Use

- 已有 `lute-skills-eval` 生成的 YAML 评估报告，需要执行优化
- 需要提升 Skill 评分（目标 >= 85分）
- 需要自动修复 Schema 合规性问题
- 需要补全标准目录结构
- 需要系统性修复 Skill 问题

## 何时不该使用 / When Not to Use

- 没有评估报告（先使用 `lute-skills-eval` 生成）
- 只需要简单的格式调整（手动编辑更快）
- 需要完全重写 Skill（建议重新设计）

## 快速开始 / Quick Start

### 方式 1: 从评估报告优化（推荐）

```bash
/lute-skills-opt /path/to/evaluation-report.yaml
```

### 方式 2: 直接优化（自动评估）

```bash
/lute-skills-opt /path/to/skill-folder --auto-eval
```

### 方式 3: 与 Eval 联动（自动循环）

```bash
/lute-skills-opt /path/to/skill --eval-loop --target-score=85
```

## 核心能力 / Core Capabilities

### 1. 解析结构化评估报告

读取 YAML 格式评估报告，提取：
- 六维度评分详情
- 分类问题清单（error / warning / info）
- 自动修复建议（auto_fix）
- 人机协作建议（manual_review）

### 2. 自动修复（Auto Fix）

支持自动修复的问题类型：

| 问题类型 | 修复操作 | 示例 |
|----------|----------|------|
| name 格式错误 | 替换下划线为连字符 | `my_skill` → `my-skill` |
| 缺少 version | 添加默认版本 | `version: "1.0.0"` |
| 缺少 complexity | 根据长度自动判断 | body < 2000 → `minimal` |
| 第二人称语态 | 改为祈使语态 | "运行命令" |
| 目录缺失 | 创建目录 + .gitkeep | `mkdir examples/` |

### 3. 人机协作修复（Human Collaboration）

需要人工确认的问题类型：

| 问题类型 | 协作方式 |
|----------|----------|
| description 优化 | 预览修改前后的 diff，确认或调整 |
| 方法论审计 | 询问用户选择竞争壁垒类型 |
| 核心流程优化 | 展示优化建议，用户确认后应用 |
| 内容补充 | 提示用户提供缺失内容 |

### 4. 评分验证

优化后自动运行评估，验证：
- 评分是否提升
- 是否达到目标分数（默认 85分）
- 新问题是否引入

## 优化流程 / Optimization Process

### Step 1: 解析评估报告

读取 YAML 报告，提取：
```yaml
scores:          # 当前评分
issues:          # 问题清单
optimization_plan:  # 优化计划
  auto_fixable:     # 可自动修复
  manual_review:    # 需人工确认
```

### Step 2: 生成优化计划

分析并生成优化批次：

**批次 1: Schema 合规性修复**（高优先级）
- name 格式修正
- 添加缺失的 version/complexity/compatibility
- 修复 description 格式问题

**批次 2: 内容质量优化**（中优先级）
- 修复写作语态
- 添加 When to Use / When Not to Use
- 优化核心工作流

**批次 3: 方法论审计**（人工协作）
- 提示用户选择竞争壁垒类型
- 协助撰写差异化价值说明

**批次 4: 结构补全**（低优先级）
- 创建缺失目录
- 生成 README.md

### Step 3: 执行自动修复

展示评分变化、修复批次、受影响文件和回退点。自动修复只处理确定性问题，例如 kebab-case、缺失版本号、祈使语态和安全目录迁移。

### Step 4: 人机协作确认

对 description、方法论审计、核心流程补强等判断型问题，先展示 diff 和取舍，再等待确认。未经确认不要替用户补业务事实或竞争壁垒。

### Step 5: 验证结果

执行验证：
1. 运行 `lute-skills-eval` 重新评估
2. 对比优化前后评分
3. 确认是否达到目标分数
4. 输出优化报告

## 输入格式 / Input Format

评估报告至少包含 `skill_info`、`eval_info`、`scores`、`issues` 和 `optimization_plan`。每个 issue 必须能映射到 `auto_fixable` 或 `manual_review`，并标明影响分值、修复动作和风险。

## 输出格式 / Output Format

### 优化后 Skill

直接修改目标 Skill 文件，创建备份：
```
skill-name/
├── SKILL.md.bak.2026-04-02    # 备份
├── SKILL.md                   # 优化后
└── ...
```

### 优化报告

输出优化摘要、执行的修复、人工确认项、验证结果和剩余风险。报告应足够支持回溯，不重复粘贴完整 diff。

## 目录结构要求 / Directory Structure Requirements

**单一权威源**：所有目录的"必需 / 推荐 / 可选"语义以 `docs/universal-skill-schema.md` 的"目录与文件规范"章节为准。本 Skill 不再单独定义。

### 文件分级（引用自 Schema）

| 文件 | 等级 | 处理 |
|------|------|------|
| `SKILL.md` | required | 缺失阻塞发布 |
| `README.md` | recommended | 缺失 → warning，发布前补齐 |
| `.skill-meta/manifest.yaml` | recommended | 推荐为 MCP 准备 |

### 目录分级（引用自 Schema）

| 目录 | 等级 | 处理 |
|------|------|------|
| `references/` | optional（complex 推荐） | complex 缺失 → warning；其他 → info |
| `examples/` | optional | 缺失 → info |
| `scripts/` | optional | 缺失 → info |
| `tests/` | optional | 缺失 → info |
| `assets/` | optional | 缺失 → info |
| `eval-reports/` | optional | 缺失 → info |

### 完整目录结构（参考形态）

```
skill-name/
├── README.md                 # recommended
├── SKILL.md                  # required
├── .skill-meta/manifest.yaml # recommended
├── references/               # optional
├── examples/                 # optional
├── scripts/                  # optional
├── tests/                    # optional
└── eval-reports/             # optional
```

### Opt 的修复策略

当用户使用本 Skill 优化时：

1. **required 缺失** → 报错，不能自动修复（除 SKILL.md 由用户提供）
2. **recommended 缺失** → 询问用户是否补齐（不强制）
3. **optional 缺失** → 仅在 complex Skill 缺 `references/` 时主动建议；其他不主动创建空目录

### 目录规范化规则

**核心原则**：除 `README.md` 和 `SKILL.md` 外，其他文件应放在对应目录中。但**不为了过验证而创建空目录**。

#### 清理规则
- 根目录推荐只存在：`README.md`、`SKILL.md`、`.skill-meta/`、以及实际有内容的子目录
- 辅助文档（决策规则、故障模式、参考资料等）应移至 `references/`
- 示例文件应移至 `examples/`
- 脚本文件应移至 `scripts/`

#### 路径更新要求
- 移动文件后，必须同步更新 `SKILL.md` 和 `README.md` 中引用的文件路径
- 确保所有相对路径指向新位置

### 目录缺失错误代码

| 错误码 | 问题 | 等级 | 自动修复 |
|--------|------|------|----------|
| D001 | 缺少 `README.md` | warning | ✅ 可自动生成（用户确认） |
| D002 | 缺少 `SKILL.md` | error | ❌ 无法自动修复 |
| D003 | 缺少 `.skill-meta/manifest.yaml` | warning | ✅ 可自动生成（用户确认） |
| D004 | complex Skill 缺少 `references/` | warning | ✅ 可建议创建 |
| D005 | 缺少 `examples/` | info | 仅在用户请求时创建 |
| D006 | 缺少 `scripts/` | info | 仅在用户请求时创建 |
| D007 | 缺少 `tests/` | info | 仅在用户请求时创建 |

## 优化模式库 / Optimization Patterns

详见 `references/optimization-patterns.md`

### Schema 合规性修复模式

- **S001**: name 格式修正
- **S002**: 添加 version
- **S003**: 添加 complexity
- **S004**: 添加 compatibility

### 内容质量优化模式

- **B001**: 修复写作语态
- **B002**: 添加 When to Use
- **B003**: 添加 When Not to Use
- **B004**: 优化核心工作流

### 方法论审计模式

- **M001**: 添加竞争壁垒声明
- **M002**: 同质化检测说明

### 目录结构补全模式

- **D001**: 创建缺失目录
- **D002**: 生成 README.md

## 与 Eval 的联动循环 / Eval-Opt Loop

### 单次评估-优化流程

```
Eval → 生成报告 → Opt 读取 → 自动修复 → 人工确认 → 验证 → 输出
```

### 自动循环模式

```
while score < target and iterations < max:
    Eval → 评估
    if score >= target:
        break
    Opt → 优化
    iterations += 1
```

### 循环终止条件

1. 评分 >= 目标分数（默认 85分）
2. 迭代次数 >= 最大次数（默认 3）
3. 评分不再提升（停滞检测）

## 安全机制 / Safety Mechanisms

- **备份机制**: 每次优化前创建 `.bak.{timestamp}` 备份
- **渐进式执行**: 分批次执行，每批验证
- **评分监控**: 确保评分只升不降，否则回滚
- **用户确认**: 关键修改需确认，可预览 diff

## 依赖 / Dependencies

- `lute-skills-eval` - 生成评估报告（方式2/3时）
- `references/universal-skill-schema.md` - 优化标准
- `scripts/validate-skill.py` - 验证结果

## 参考资源 / Resources

- `references/optimization-patterns.md` - 优化模式库
- `references/human-collaboration-guide.md` - 人机协作指南

## 版本历史 / Changelog

### v2.0.0 (2026-04-02)
- 支持新的六维度评估报告格式
- 新增自动循环模式（--eval-loop）
- 优化人机协作流程
- 支持评分验证和自动回滚

### v1.0.0
- 初始版本
- 五维度评估报告支持

---

**版本**: 2.0.0 | **配套 Eval 版本**: 2.0.0 | **协作模式**: 自动 + 人机
