---
name: lute-skills-eval
description: |
  基于 Universal Skill Schema 对 Skill 进行六维度深度评估，生成结构化评估报告。
  当用户说"评估 skill"、"检查 skill 质量"、"分析 skill 结构"、
  "skill 评分"、"skill 哪里需要改进"、"schema 合规检查"时使用。
  触发词：评估 skill、skill 质量检查、skill 分析、skill 评分、
  skill 诊断、skill 审查、skill 评估报告、schema 检查。
version: "2.0.0"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  cursor: { status: "native" }
  kimi: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
---

# Lute Skills Eval - Skill 评估师 (Schema 标准版)

基于 [Universal Skill Schema](references/universal-skill-schema.md) 对 Skill 进行六维度深度评估，生成标准化 YAML 评估报告。

## 何时使用 / When to Use

- 需要评估 Skill 质量并获取改进建议
- 需要生成标准化的 Skill 评估报告
- 需要检查 Skill 符合 Universal Skill Schema 的程度
- 需要在优化前进行诊断分析
- 需要验证 Skill 是否达到发布标准（> 85分）

## 何时不该使用 / When Not to Use

- 不需要生成评估报告，只想快速验证结构（直接用 `validate-skill.py`）
- Skill 文件夹不存在或路径错误
- 非 Skill 相关的通用代码审查

## 快速开始 / Quick Start

### 基本用法

```bash
/lute_skills_eval /path/to/skill-folder
```

### 输出文件

- `{skill-name}-evaluation-report.yaml` - 结构化评估报告（供 lute-skills-opt 使用）
- `{skill-name}-evaluation-summary.md` - 人类可读摘要

## 评估体系 / Evaluation System

### 六维度评分（内容导向）

| 维度 | 权重 | 说明 | Schema 来源 |
|------|------|------|-------------|
| **Schema 合规性** | 20% | 符合 Universal Skill Schema 规范 | 全文规范 |
| **Frontmatter 质量** | 25% | name、description、version、complexity、compatibility | Frontmatter 字段详解 |
| **Body 内容质量** | 30% | 核心结构、写作风格、渐进式披露 | Markdown Body 规范 |
| **方法论审计** | 15% | 差异化价值、竞争壁垒、同质化检测 | 阶段0: 方法论审计 |
| **质量门槛达标** | 10% | DoD 检查清单 | 质量门槛章节 |
| **目录结构** | 5% ⭐ | 目录完整性（已压低） | 文件结构 |

**总计**: 100%（目录结构权重从 15% 降至 5%，强调内容质量）

### 各维度详细标准

#### 1. Schema 合规性 (20%)

**检查项 (Checklist)**:

| 检查点 | 权重 | 通过标准 |
|--------|------|----------|
| name 格式 | 5% | kebab-case，无空格、无大写、无下划线 |
| description 结构 | 5% | 包含功能 + 触发条件 + 触发词 |
| description 格式 | 4% | 无 XML 标签 `< >`，使用第三人称 |
| complexity 声明 | 3% | 已声明且为 minimal/standard/complex 之一 |
| compatibility 声明 | 3% | 至少声明 claude/kimi/cursor 中一个 |

**评分标准**:
```
100分 = 全部通过
 85分 = 1项未通过
 70分 = 2项未通过
 55分 = 3项+未通过
```

#### 2. Frontmatter 质量 (25%)

**检查项**:

| 检查点 | 权重 | 通过标准 |
|--------|------|----------|
| description 长度 | 5% | 200-1024 字符（理想区间） |
| 触发短语具体性 | 8% | 包含 3+ 种具体触发表达方式 |
| 触发词覆盖度 | 7% | 覆盖同义词、变体、隐含需求 |
| 防过度触发 | 5% | 说明不适用场景或限制条件 |

**Description 质量检查**:
- ✅ 良好: "处理 PDF 文档的提取、转换。当用户提及'PDF转Word'、'提取PDF文字'、'合并PDF'时使用。"
- ❌ 不足: "帮助处理文档"
- ❌ 不足: "你可以使用这个技能来处理PDF"（第二人称）

#### 3. Body 内容质量 (30%)

**检查项**:

| 检查点 | 权重 | 通过标准 |
|--------|------|----------|
| 写作语态 | 6% | 使用祈使语态，无第二人称"你应该" |
| 核心工作流 | 8% | 步骤清晰，可操作，有明确输入输出 |
| 适用性说明 | 6% | 包含 When to Use / When Not to Use |
| 错误处理 | 5% | 包含常见错误及解决方案 |
| 长度合规 | 5% | 符合 complexity 对应的长度限制 |

**长度限制 (Length Limits)**:

| complexity | 最大长度 | 评分 |
|------------|---------|------|
| minimal | 2000 字符 | 100分 |
| standard | 4000 字符 | 100分 |
| complex | 8000 字符 | 100分 |
| 超限 10% | - | 80分 |
| 超限 30% | - | 60分 |

#### 4. 方法论审计 (15%)

基于 Schema **阶段0: 方法论审计**。

**同质化检测 (Homogenization Detection)**:

| 问题 | 风险等级 |
|------|----------|
| 方法是公开教科书式流程？ | 高 |
| 几乎任何 AI 都会给出类似步骤？ | 高 |
| 主要靠模板填空，而非判断？ | 高 |
| 没有任何行业语境或私有视角？ | 高 |

**命中 2 项以上 = 高风险**，应扣分。

**竞争壁垒评估 (Competitive Moat)**:

一个真正有价值的 Skill，至少应命中 1 项：

| 壁垒类型 | 加分 |
|----------|------|
| 私有数据（内部 SOP、客服记录） | +4% |
| 行业洞察（只有深耕该行业才有的判断） | +4% |
| 失败案例（常见坑、踩雷点） | +3% |
| 反共识框架（与通用建议不同但更有效） | +4% |

**评分**:
- 100分: 有明确竞争壁垒 + 非通用流程
- 85分: 有一定差异化
- 70分: 通用流程但有部分优化
- 55分: 高同质化风险

#### 5. 质量门槛达标 (10%)

基于 Schema **质量门槛 (DoD)** 章节。

**检查清单 (DoD Checklist)**:

| 检查项 | 权重 | 说明 |
|--------|------|------|
| 单一职责明确 | 2% | 一句话能说清做什么、不做什么 |
| 差异化价值 | 2% | 通过方法论审计或有明显竞争壁垒 |
| 触发准确 | 2% | 在预期场景下能可靠触发 |
| 可测试 | 2% | 有关键路径的验证方式 |
| 可打包 | 2% | `zip -r` 能生成可用产物 |

#### 6. 目录结构 (5%) ⭐

**已压低权重**，仅检查基本存在性。

| 检查项 | 权重 | 要求 |
|--------|------|------|
| SKILL.md 存在 | 2% | 必需 |
| references/ 存在 | 1% | 推荐 |
| examples/ 存在 | 1% | 推荐 |
| scripts/ 存在 | 1% | 推荐 |

**注意**: 结构问题不影响内容质量评分。

## 评估流程 / Evaluation Process

### Step 1: 解析 SKILL.md

1. 读取并解析 YAML frontmatter
2. 提取 Markdown body
3. 检查文件编码和格式

### Step 2: 六维度评分

按上述标准逐项评分，计算加权总分：

```
总分 = Σ(维度得分 × 维度权重)
```

### Step 3: 生成问题清单

按严重程度分类：

| 级别 | 标识 | 说明 | 处理优先级 |
|------|------|------|-----------|
| error | ❌ | 违反 Schema 必需规范 | 必须修复 |
| warning | ⚠️ | 影响质量但未违反必需规范 | 推荐修复 |
| info | ℹ️ | 可选优化建议 | 可选修复 |

### Step 4: 生成结构化报告

输出 YAML 格式报告，包含：
- 六维度详细评分
- 分类问题清单
- 自动修复建议
- 人机协作建议

## 输出格式 / Output Format

### YAML 评估报告

```yaml
# 元信息 / Metadata
eval_info:
  skill_name: "skill-name"
  skill_path: "/path/to/skill"
  eval_date: "2026-04-02"
  schema_version: "1.1.0"
  evaluator: "lute-skills-eval@2.0.0"

# 总体评分 / Overall Scores
scores:
  overall: 87
  status: "good"  # excellent(95+)/good(85-94)/needs_optimization(70-84)/needs_refactor(<70)
  threshold_check:
    target: 85
    passed: true
    
  breakdown:
    schema_compliance: 
      score: 95
      weight: 20
      weighted: 19.0
      status: "excellent"
    frontmatter_quality:
      score: 85
      weight: 25
      weighted: 21.25
      status: "good"
    body_quality:
      score: 90
      weight: 30
      weighted: 27.0
      status: "excellent"
    methodology_audit:
      score: 80
      weight: 15
      weighted: 12.0
      status: "good"
    quality_gate:
      score: 100
      weight: 10
      weighted: 10.0
      status: "excellent"
    directory_structure:
      score: 80
      weight: 5
      weighted: 4.0
      status: "good"

# 问题清单 / Issues
issues:
  schema_compliance:
    - id: "S001"
      severity: "error"
      field: "name"
      message: "name 包含下划线，应使用 kebab-case"
      fix_type: "auto"
      fix_action: "replace_underscore_with_dash"
      
  frontmatter_quality:
    - id: "F001"
      severity: "warning"
      field: "description"
      message: "description 缺少不适用场景说明，可能导致过度触发"
      fix_type: "manual"
      suggestion: "在 description 中添加'不适用场景'说明"
      
  body_quality:
    - id: "B001"
      severity: "warning"
      field: "tone"
      message: "使用第二人称'你应该'，应改为祈使语态"
      fix_type: "auto"
      fix_action: "change_to_imperative"
      
  methodology_audit:
    - id: "M001"
      severity: "info"
      message: "未明确体现竞争壁垒，可能为通用流程"
      fix_type: "manual"
      suggestion: "考虑添加行业洞察、失败案例或反共识框架"
      
  quality_gate:
    - id: "Q001"
      severity: "warning"
      message: "缺少明确的可测试关键路径"
      fix_type: "manual"
      suggestion: "在文档中添加测试方法或验证步骤"
      
  directory_structure:
    - id: "D001"
      severity: "info"
      field: "examples"
      message: "缺少 examples/ 目录"
      fix_type: "auto"
      fix_action: "mkdir_and_gitkeep"

# 优化建议 / Optimization Plan
optimization_plan:
  auto_fixable:
    - id: "S001"
      action: "自动替换下划线为连字符"
    - id: "B001"
      action: "自动移除第二人称"
    - id: "D001"
      action: "自动创建目录"
      
  manual_review:
    - id: "F001"
      action: "人工审查：添加不适用场景说明"
    - id: "M001"
      action: "人工审查：添加竞争壁垒"
    - id: "Q001"
      action: "人工审查：添加测试方法"
  
  expected_improvement:
    after_auto_fix: 92
    after_all_fixes: 96

# 状态与建议 / Status
status: "good"  # excellent / good / needs_optimization / needs_refactor
recommendation: "已达到发布标准（>85分），建议修复 warning 级别问题以提升至优秀"
```

## 评分标准汇总 / Scoring Summary

### 状态分类

| 总分 | 状态 | 建议 |
|------|------|------|
| 95-100 | 优秀 (excellent) | 可以发布，可选小幅优化 |
| 85-94 | 良好 (good) | 可以发布，推荐修复 warning |
| 70-84 | 需要优化 (needs_optimization) | 必须优化后再发布 |
| < 70 | 需要重构 (needs_refactor) | 建议重新设计 |

### 发布门槛

- **必需**: 总分 >= 85分
- **必需**: 无 error 级别问题
- **推荐**: 无 warning 级别问题

## 与 Opt 的联动 / Integration with Opt

评估报告可直接作为 `lute-skills-opt` 的输入：

```bash
# 方式1: 评估后直接优化
/lute_skills_eval /path/to/skill --auto-opt

# 方式2: 先生成报告，再优化
/lute_skills_eval /path/to/skill
/lute_skills_opt /path/to/skill-evaluation-report.yaml
```

## 依赖 / Dependencies

- `references/universal-skill-schema.md` - 评估标准源文档
- `scripts/validate-skill.py` - 基础结构验证

## 参考资源 / Resources

- `references/evaluation-guide.md` - 详细评估指南
- `references/scoring-criteria.md` - 评分标准详解

## 版本历史 / Changelog

### v2.0.0 (2026-04-02)
- 重构评估体系，对齐 Universal Skill Schema v1.1.0
- 六维度评分（内容导向，目录结构权重降至 5%）
- 新增 Schema 合规性、方法论审计、质量门槛维度
- 输出结构化 YAML 报告，支持自动化优化

### v1.0.0
- 初始版本
- 五维度评分（目录结构权重 15%）

---

**版本**: 2.0.0 | **Schema 版本**: 1.1.0 | **评估维度**: 六维度（内容导向）
