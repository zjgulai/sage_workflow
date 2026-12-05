---
name: lute-skills-eval
description: |
  基于 Universal Skill Schema 对 Skill 进行六维度深度评估，检查 routing quality、positive/negative loading 和 boundary cases，并生成结构化评估报告。
  当用户说"评估 skill"、"检查 skill 质量"、"分析 skill 结构"、
  "skill 评分"、"skill 哪里需要改进"、"schema 合规检查"时使用。
  触发词：评估 skill、skill 质量检查、skill 分析、skill 评分、
  skill 诊断、skill 审查、skill 评估报告、schema 检查、
  评测 skill、结构质量评估、routing/触发词检查、正文质量评估、
  批量评估排序、误触发检查、漏触发检查、路由准确率、触发质量评分、
  方法论同质化检查。
version: "2.1.0"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  cursor: { status: "native" }
  kimi: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
---

# Lute Skills Eval - Skill 评估师 (Schema 标准版)

基于 [Universal Skill Schema](references/universal-skill-schema.md) 对 Skill 进行六维度深度评估，补充 loading/routing quality 检查，生成标准化 YAML 评估报告。

## 何时使用 / When to Use

- 需要评估 Skill 质量并获取改进建议
- 需要生成标准化的 Skill 评估报告
- 需要检查 Skill 符合 Universal Skill Schema 的程度
- 需要在优化前进行诊断分析
- 需要验证 Skill 是否达到发布标准（> 85分）
- 需要检查 description 是否误触发、漏触发或缺少 negative loading cases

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

使用六维度内容导向评分，目录结构只占 5%，避免把空目录补齐误判为质量提升。

| 维度 | 权重 | 重点 |
|------|------|------|
| Schema 合规性 | 20% | `name`、`description`、`complexity`、`compatibility` |
| Frontmatter 质量 | 25% | 触发条件具体、覆盖充分、不过度触发 |
| Body 内容质量 | 30% | 工作流清晰、祈使语态、渐进式披露、长度合规 |
| 方法论审计 | 15% | 差异化价值、竞争壁垒、同质化风险 |
| 质量门槛 | 10% | 单一职责、可测试、可打包 |
| 目录结构 | 5% | 只检查必要结构和有效引用 |

细则见 `references/scoring-criteria.md` 和 `references/evaluation-guide.md`。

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

Frontmatter 质量和质量门槛必须检查 routing quality。缺少 positive loading、negative loading 或 boundary cases 时，不得给满分。详细模板见 `references/loading-routing-evaluation.md`。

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

报告必须包含 `eval_info`、`scores`、`issues`、`optimization_plan`、`status`、`recommendation`。问题项必须声明 `severity`、`field`、`message`、`fix_type`，供 `lute-skills-opt` 读取。完整字段样例见 `references/evaluation-guide.md`。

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

## 批量评估模式 / Batch Evaluation

支持一次性扫描 `skills/` 目录下全部 Skill，输出汇总评估报告。

### 用法

```bash
/lute_skills_eval /path/to/skills --batch
/lute_skills_eval /path/to/skills --batch --min-score=70
```

### 输出

批量报告包含：评分分布统计、问题聚合（按类型）、优先修复队列。

详见 `references/batch-evaluation.md`。

## 依赖 / Dependencies

- `references/universal-skill-schema.md` - 评估标准源文档
- `scripts/validate-skill.py` - 基础结构验证

## 参考资源 / Resources

- `references/evaluation-guide.md` - 详细评估指南
- `references/scoring-criteria.md` - 评分标准详解
- `references/loading-routing-evaluation.md` - 加载触发、误触发和边界评估模板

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

**版本**: 2.1.0 | **Schema 版本**: 1.1.0 | **评估维度**: 六维度（内容导向）+ routing quality
