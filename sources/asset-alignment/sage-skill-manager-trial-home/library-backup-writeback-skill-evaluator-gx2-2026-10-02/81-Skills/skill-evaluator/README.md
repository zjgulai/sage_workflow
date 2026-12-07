# Skill评估师（skill-evaluator）

> 基于 Universal Skill Schema 的六维度深度评估工具

## 简介

`skill-evaluator` 是一个用于评估 Skill 质量的工具 Skill。基于 Universal Skill Schema v1.1.0 对给定的 Skill 进行**六维度深度评估**，并检查 loading/routing quality，生成结构化的评估报告，供优化流程（`skill-optimizer`）使用。

## 核心特性

- **六维度评估**（内容导向）：
  - Schema 合规性 (20%)
  - Frontmatter 质量 (25%)
  - Body 内容质量 (30%)
  - 方法论审计 (15%)
  - 质量门槛达标 (5%)
  - 目录结构 (5%)

- **结构化输出**：YAML 评估报告，可被 `skill-optimizer` 直接消费
- **标准化评分**：严格遵循 Universal Skill Schema v1.1.0
- **路由质量评估**：检查 positive loading、negative loading、boundary cases 和 accessory-file-read cases

## 快速使用

```bash
/skill-evaluator /path/to/skill-folder
```

批量模式：

```bash
/skill-evaluator /path/to/skills --batch --min-score=70
```

## 输出文件

- `{skill-name}-evaluation-report.yaml` - 结构化评估报告（供优化流程使用）
- `{skill-name}-evaluation-summary.md` - 人类可读摘要

## 评分体系

### 六维度权重

| 维度 | 权重 | 说明 |
|------|------|------|
| Schema 合规性 | 20% | 符合 Universal Skill Schema 规范 |
| Frontmatter 质量 | 25% | name、description、version、complexity、compatibility |
| Body 内容质量 | 30% | 核心结构、写作风格、渐进式披露 |
| 方法论审计 | 15% | 差异化价值、竞争壁垒、同质化检测 |
| 质量门槛达标 | 5% | DoD 检查清单 |
| 目录结构 | 5% | 目录完整性 |

### 发布门槛

- **优秀 (excellent)**：95-100 分
- **良好 (good)**：85-94 分，可以发布
- **需要优化**：70-84 分，必须优化后再发布
- **需要重构**：< 70 分

## 辅助脚本（可选，离线自包含）

两个脚本仅依赖 Python 标准库，可单独执行：

```bash
# 结构/规范自检：0=通过 1=存在 error 2=用法错误
python3 scripts/validate-skill.py <skill_dir>

# 自包含静态前置验证（frontmatter 合规性与目录结构）
python3 scripts/run.py <skill_dir>
```

## 目录结构

```
skill-evaluator/
├── README.md                 # 本文件
├── SKILL.md                  # Skill 定义（六维度评估流程）
├── LICENSE                   # MIT
├── .skill-meta/
│   └── manifest.yaml         # 元数据
├── scripts/                  # 辅助脚本（validate-skill.py / run.py）
├── examples/                 # 评估报告样例（.md 摘要 / .yaml 主产物）
│   ├── sample-evaluation-report.md
│   └── sample-evaluation-report.yaml
├── references/               # 参考文档
│   ├── universal-skill-schema.md     # 评估标准源文档
│   ├── evaluation-guide.md           # 详细评估指南
│   ├── scoring-criteria.md           # 评分标准详解
│   ├── batch-evaluation.md           # 批量评估模式规范
│   └── loading-routing-evaluation.md # 加载与路由评估模板
└── tests/
    └── loading-routing-cases.md      # 加载与路由用例集
```

## 评估流程

1. **解析 SKILL.md**：提取 frontmatter 和 body
2. **六维度评分**：按 Schema 标准逐项评分
3. **问题分类**：error / warning / info
4. **生成报告**：YAML 结构化输出

## 相关 Skill

- `skill-optimizer`（Skill优化器） - 基于评估报告执行优化

## 版本

- 当前版本: 2.2.0
- Schema 版本: 1.1.0

### 版本历史

**v2.2.0** (2026-09-30):
- 身份统一 `skill-evaluator`（目录/frontmatter/manifest 三方一致，display_name 保留中文）
- 辅助脚本节与 CLI 范例；移除旧 doctor 报告与空目录；补自动化测试与真实评估报告样例（examples/）

**v2.1.0** (2026-05-31):
- 新增加载与路由质量评估模板
- 明确 negative loading 和 boundary cases 对评分的影响

**v2.0.0** (2026-04-02):
- 重构为六维度评估体系
- 目录结构权重从 15% 降至 5%
- 新增 Schema 合规性、方法论审计、质量门槛维度
- 输出结构化 YAML 报告

**v1.0.0**:
- 初始版本
- 五维度评估（目录结构权重 15%）

## 兼容性

| 平台 | 状态 | 备注 |
|------|------|------|
| Claude | native | 完整支持 |
| Cursor | native | 完整支持 |
| Kimi | native | 完整支持 |
| GPT | bridge | 支持评估，输出需适配 |
| MiniMax | bridge | 支持评估，输出需适配 |

---

**中文为主，英文为辅** | **内容导向** | **Schema 标准**
