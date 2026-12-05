---
name: lute-skills-creator
description: |
  创建生产级 Agent Skill，整合 Iron Law Testing、CSO 优化、Universal Skill Schema 标准。
  当用户说"创建 skill"、"Iron Law 测试"、"CSO 优化"、"新建 skill"、
  "skill 设计"、"description 触发器"、"路由触发器"、"skill 骨架"时使用。
  触发词：创建 skill、Iron Law、CSO、skill 测试、新建 skill、skill 设计、
  description 触发器、路由触发器、skill 骨架、skill 模板、
  skill 重构、分类整理、渐进式披露、Technique/Pattern/Reference 分类。
  不适用：skill 质量评估与评分（→ lute-skills-eval）、评估报告驱动的修复
  （→ lute-skills-opt）；本 skill 只做创建与 Iron Law 测试。
version: "3.1.0"
complexity: "complex"
compatibility:
  claude:
    status: "native"
  kimi:
    status: "native"
  cursor:
    status: "native"
  gpt:
    status: "bridge"
    limitations: ["渐进式披露 (Progressive Disclosure) 需模拟"]
  minimax:
    status: "bridge"
    limitations: ["需中文优化"]
---

# Lute Skills Creator - Skill 创建工具

整合 Skill 创建（Iron Law Testing + CSO 优化）、设计边界、质量评估（六维度）、自动优化的完整闭环。基于 Universal Skill Schema 标准，支持 Claude + Kimi + Cursor 核心联盟及 GPT/MiniMax 桥接。

## 快速开始

### 3步创建 Skill

1. **选择模板**
   ```bash
   cp -r assets/templates/standard-skill ./my-skill
   ```

2. **编辑 SKILL.md**
   - 填写 name（kebab-case）
   - 编写 description（功能 + 触发词）
   - 声明 complexity（minimal/standard/complex）

3. **验证**
   ```bash
   python scripts/validate-skill.py ./my-skill
   ```

## 核心原则 / Core Principles

### 1. Iron Law Testing（严格测试法）

**NO SKILL WITHOUT A FAILING TEST FIRST**

创建 Skill 前，必须先验证"没有该 Skill 时 agent 会失败"。

```
RED → GREEN → REFACTOR → PUBLISH
(基线失败) → (最小修复) → (加固闭环) → (通过后发布)
```

详细方法见 `references/iron-law-testing.md`

### 2. CSO 优化（可发现性优化）

**核心规则**: description 描述触发条件，而非工作流。

高质量的 description 包含：功能 + 时机 + 触发词

详细方法见 `references/cso-optimization.md`

### 2.5 Skill 设计边界

**核心规则**: 先证明行为会失败，再决定是否写 Skill。

创建或评审 Skill 时，读取 `references/skill-design-boundaries.md`，检查：

- 该能力是否真正改变 agent 行为，而不是普通文档。
- description 是否是路由触发器，而不是功能摘要。
- 正文是否只保留模型容易做错的判断、边界和 gotchas。
- 是否补齐 positive loading、negative loading 和 boundary evals。

### 3. 渐进式披露 (Progressive Disclosure)
```
Metadata (头部元数据) → SKILL.md (技能文档) → Resources (资源文件)
(始终加载)           → (触发时加载)      → (需要时加载)
```

### 4. 复杂度分级 (Complexity Levels)
- **minimal** (极简): < 2000 字符，简单任务
- **standard** (标准): < 4000 字符，大多数 Skill
- **complex** (复杂): < 8000 字符，复杂工作流

### 5. Skill Types（技能类型）

| 类型 | 定义 | 测试策略 |
|------|------|----------|
| **Technique** | 有明确步骤的方法 | 新场景执行题，验证步骤完整 |
| **Pattern** | 思维框架或决策模型 | 归因题，验证判断正确 |
| **Reference** | 可检索知识库 | 检索+应用题，验证信息准确 |

详细方法见 `references/skill-types.md`

## 创建流程 / Creation Workflow

简化版流程（详细版见 `references/step-by-step-guide.md`）：

1. **需求分析** - 确定用例、触发词、Skill Type
2. **架构设计** - 选择 complexity 级别
3. **Iron Law RED** - 验证无 Skill 时失败
4. **编写 SKILL.md** - frontmatter + body
5. **Iron Law GREEN** - 最小修复
6. **添加资源** - scripts/, references/, examples/
7. **验证** - 运行验证工具
8. **Iron Law REFACTOR** - 压力测试
9. **评估优化** - 运行 lute-skills-eval → lute-skills-opt
10. **桥接** - 转换为 GPT/MiniMax 格式（如需要）

## 资源引用 / Resources

### 详细指南 (Detailed Guides)
- `references/step-by-step-guide.md` - 完整10步流程
- `references/iron-law-testing.md` - Iron Law Testing (RED→GREEN→REFACTOR)
- `references/cso-optimization.md` - CSO 优化与触发词技巧
- `references/skill-design-boundaries.md` - Skill 设计边界、gotchas 与维护规则
- `references/skill-types.md` - Skill 类型框架 (Technique/Pattern/Reference)
- `references/best-practices.md` - 最佳实践汇总
- `references/troubleshooting.md` - 常见问题解答
- `references/cross-model-adaptation.md` - 跨模型适配详情
- `references/universal-skill-schema.md` - Universal Skill Schema 规范

### 工具 (Tools)
- `scripts/validate-skill.py` - 验证工具 (Validation Tool)
- `scripts/convert-for-model.py` - 模型转换工具 (Model Conversion)

### 配套 Skills
- `lute-skills-eval` - 六维度质量评估
- `lute-skills-opt` - 基于评估报告的自动优化

### 模板 (Templates)
- `assets/templates/minimal-skill/` - 最简结构 (Minimal Structure)
- `assets/templates/standard-skill/` - 标准结构 (Standard Structure)
- `assets/templates/complex-skill/` - 完整结构 (Complex Structure)

## 快速参考 / Quick Reference

### Frontmatter 模板 (Frontmatter Template)
```yaml
---
name: my-skill                        # Skill 名称（kebab-case）
description: |                       # 描述（功能 + 触发条件）
  [功能]。当用户[触发条件1]、[触发条件2]时使用。
version: "1.0.0"                     # 版本号（语义化版本）
complexity: "standard"               # 复杂度（minimal/standard/complex）
compatibility:                       # 兼容性声明
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
---
```

### 常用命令 (Common Commands)
```bash
# 验证 Skill 结构
python scripts/validate-skill.py ./my-skill

# 转换为 GPT/MiniMax 格式
python scripts/convert-for-model.py ./my-skill --target gpt
python scripts/convert-for-model.py ./my-skill --target minimax
```

### Token 效率 (Token Efficiency)

| Skill 类型 | 目标 |
|------------|------|
| 高频加载 | < 200 词 |
| 普通 Skill | < 500 行 |
| 重型参考 | 放 `references/` |

### 质量门槛 (Quality Gates)

发布前必须通过：
- [ ] Iron Law Testing (RED → GREEN → REFACTOR)
- [ ] `name` 符合 kebab-case
- [ ] `description` 描述触发条件（非工作流）
- [ ] 使用祈使语态（无第二人称）
- [ ] 运行 `lute-skills-eval` 评分 >= 85
- [ ] 运行 `lute-skills-opt` 修复问题

---

**文档版本**: 3.1.0 | **核心联盟**: Claude 🤝 Kimi 🤝 Cursor
