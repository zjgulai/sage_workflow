---
name: lute-skills-opt
description: |
  读取 lute-skills-eval 生成的结构化评估报告，执行自动修复和人机协作优化。
  当用户说"优化 skill"、"改进 skill"、"修复 skill 问题"、
  "根据评估报告优化"、"提升 skill 评分"时使用。
  触发词：优化 skill、改进 skill、修复 skill、skill 优化、
  skill 提升、skill 重构、执行优化。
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
| 第二人称语态 | 移除"你应该" | "你应该运行" → "运行" |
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

展示自动修复计划：

```
┌─────────────────────────────────────────────┐
│ 自动修复计划                                 │
├─────────────────────────────────────────────┤
│ 评分: 72/100 → 预计 87/100 (+15)            │
├─────────────────────────────────────────────┤
│ Schema 合规性                               │
│ [✓] S001 修复 name 格式                     │
│ [✓] S002 添加 version                       │
│ [✓] S003 添加 complexity                    │
├─────────────────────────────────────────────┤
│ 内容质量                                    │
│ [✓] B001 修复写作语态（3处）                │
├─────────────────────────────────────────────┤
│ 目录结构                                    │
│ [✓] D001 创建 examples/                     │
│ [✓] D002 创建 scripts/                      │
└─────────────────────────────────────────────┘

确认执行? [Y/n] 
```

### Step 4: 人机协作确认

展示需人工确认的问题：

```
┌─────────────────────────────────────────────┐
│ 需人工确认                                   │
├─────────────────────────────────────────────┤
│ F001: 优化 description                      │
├─────────────────────────────────────────────┤
│ 当前:                                       │
│ "处理 PDF 文档"                             │
│                                             │
│ 建议:                                       │
│ "处理 PDF 文档的提取、转换和合并。当用户提及  │
│  'PDF转Word'、'提取PDF'时使用"               │
├─────────────────────────────────────────────┤
│ [A] 接受建议                                │
│ [M] 手动修改                                │
│ [S] 跳过                                    │
└─────────────────────────────────────────────┘
```

### Step 5: 验证结果

执行验证：
1. 运行 `lute-skills-eval` 重新评估
2. 对比优化前后评分
3. 确认是否达到目标分数
4. 输出优化报告

## 输入格式 / Input Format

### YAML 评估报告结构

```yaml
skill_info:
  name: "skill-name"
  path: "/path/to/skill"
  complexity: "standard"

eval_info:
  date: "2026-04-02"
  version: "2.0.0"

scores:
  overall: 72
  status: "needs_optimization"
  threshold_check:
    target: 85
    passed: false
  breakdown:
    schema_compliance: { score: 80, weight: 20 }
    frontmatter_quality: { score: 75, weight: 25 }
    body_quality: { score: 70, weight: 30 }
    methodology_audit: { score: 60, weight: 15 }
    quality_gate: { score: 80, weight: 10 }
    directory_structure: { score: 60, weight: 5 }

issues:
  schema_compliance:
    - id: "S001"
      severity: "error"
      field: "name"
      message: "name 包含下划线"
      fix_type: "auto"
      fix_action: "replace_underscore_with_dash"
      
  frontmatter_quality:
    - id: "F001"
      severity: "warning"
      field: "description"
      message: "description 触发词不足"
      fix_type: "manual"
      suggestion: "添加更多触发词覆盖"

optimization_plan:
  auto_fixable:
    - id: "S001"
      impact: "+3分"
  manual_review:
    - id: "F001"
      impact: "+5分"
      
  expected_improvement:
    after_auto_fix: 80
    after_all_fixes: 92
```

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

`optimization-report.md`:
```markdown
# Skill 优化报告: skill-name

## 优化摘要
- 原始评分: 72/100
- 优化后评分: 87/100
- 提升: +15分
- 状态: 良好 → 可发布

## 执行的修复

### 自动修复
| ID | 问题 | 操作 | 影响 |
|----|------|------|------|
| S001 | name 格式 | my_skill → my-skill | +3分 |
| S002 | 缺少 version | 添加 1.0.0 | +2分 |
| B001 | 写作语态 | 修复 3 处 | +4分 |

### 人机协作
| ID | 问题 | 操作 | 影响 |
|----|------|------|------|
| F001 | description | 添加触发词 | +6分 |

## 验证结果
- 所有 Schema 合规性问题已修复
- 无新引入问题
- 已达到发布标准（>=85分）
```

## 目录结构要求 / Directory Structure Requirements

所有 Skill 必须包含以下标准目录结构，这是强制要求：

### 必需文件

| 文件 | 说明 | 强制 |
|------|------|------|
| `README.md` | 快速开始指南、基本用法 | ✅ 必须 |
| `SKILL.md` | Skill 详细文档（主体） | ✅ 必须 |
| `.skill-meta/manifest.yaml` | Skill 元数据 | ✅ 必须 |

### 必需目录

| 目录 | 说明 | 强制 |
|------|------|------|
| `references/` | 参考文档 | ✅ 必须 |
| `examples/` | 使用示例 | ✅ 必须 |
| `scripts/` | 脚本目录（可为空） | ✅ 必须 |
| `tests/` | 测试相关 | ✅ 必须 |

### 完整目录结构

```
skill-name/
├── README.md                 # 快速开始指南
├── SKILL.md                  # Skill 详细文档
├── .skill-meta/
│   └── manifest.yaml         # Skill 元数据
├── references/               # 参考文档
│   ├── *.md
│   └── ...
├── examples/                 # 使用示例
│   ├── *.md
│   └── ...
├── scripts/                  # 脚本目录（即使没有脚本也必须存在）
│   └── .gitkeep             # 空目录时保留
└── tests/                    # 测试相关
    └── *.md
```

### 自动修复规则

当检测到目录结构缺失时，自动执行：

1. **创建缺失目录** - 使用 `mkdir -p` 创建所有必需目录
2. **空目录处理** - 在空的 `scripts/`、`examples/`、`tests/` 目录中放置 `.gitkeep`
3. **生成 README.md** - 如果不存在，从 SKILL.md 提取内容生成基础 README
4. **验证清单** - 修复完成后验证所有必需项存在

### 目录结构规范化规则（强制）

**核心原则：除 `README.md` 和 `SKILL.md` 外，所有文件必须放在对应目录中**

#### 清理规则
- 根目录只允许存在：`README.md`、`SKILL.md`、`.skill-meta/`、`references/`、`examples/`、`scripts/`、`tests/`
- 其他文件一律移动到对应目录或删除
- 辅助文档（决策规则、故障模式、参考资料等）→ 必须移至 `references/`
- 示例文件 → 必须移至 `examples/`
- 脚本文件 → 必须移至 `scripts/`

#### 强制整理流程
```
Step 1: 扫描根目录，识别所有非标准文件
Step 2: 分类文件类型（reference/example/script/test）
Step 3: 创建缺失的必需目录
Step 4: 移动文件到对应目录
Step 5: 为所有空目录添加 .gitkeep
Step 6: 更新 SKILL.md 和 README.md 中的文件路径引用
Step 7: 验证最终结构符合规范
```

#### 路径更新要求
- 移动文件后，必须同步更新 `SKILL.md` 中引用的文件路径
- 必须同步更新 `README.md` 中引用的文件路径
- 确保所有相对路径指向新位置

### 目录缺失错误代码

| 错误码 | 问题 | 自动修复 |
|--------|------|----------|
| D001 | 缺少 `README.md` | ✅ 自动生成 |
| D002 | 缺少 `SKILL.md` | ❌ 无法自动修复 |
| D003 | 缺少 `.skill-meta/` | ✅ 自动创建 |
| D004 | 缺少 `references/` | ✅ 自动创建 |
| D005 | 缺少 `examples/` | ✅ 自动创建 |
| D006 | 缺少 `scripts/` | ✅ 自动创建 |
| D007 | 缺少 `tests/` | ✅ 自动创建 |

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
