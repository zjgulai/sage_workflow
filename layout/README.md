# Skills 结构化管理表格

本文档说明 `skills_structure.csv` 的用途、字段定义和更新流程。

## 用途

`skills_structure.csv` 是所有 Skills 的 Cheetsheet（速查表），包含 24 个标准化 Skills，分为三大类别：

- **跨境电商（CBEC）**: 14 个 Skills，覆盖选品、Listing、市场分析、产品设计等场景
- **知识工程（KEE）**: 7 个 Skills，支持文档处理、知识提取、语义分析等能力
- **LUTE Core**: 3 个 Skills，提供 Skill 创建、评估、优化的工程化闭环

主要用途：

1. **快速了解** - 一眼看出每个 skill 的功能、输入输出、适用场景
2. **skill 选型** - 根据业务需求和技术类型筛选合适的 skill
3. **关联分析** - 发现 skills 之间的依赖和协作关系
4. **跨境电商映射** - 将技术能力映射到电商业务场景
5. **维护管理** - 跟踪 skill 的复杂度、依赖、兼容性

## 文件位置

```
/Users/pray/project/lute_skills_starlink/layout/
├── skills_structure.csv    # 主表格
├── README.md               # 本文档
└── scripts/
    └── sync_skills.py      # 自动同步脚本
```

## 字段定义

共 14 个字段：

| 字段 | 说明 | 示例 |
|------|------|------|
| **business_domain** | 业务领域 | 知识工程、文档处理、数据分析、Skill管理、跨境电商、通用工具 |
| **tech_type** | 技术类型 | Parser/Transformer/Analyzer/Optimizer/Orchestrator/Utility |
| **name** | Skill 名称 | semantic-document-chunker |
| **description** | 一句话中文描述 | 智能文档分块，保持语义边界 |
| **core_function** | 核心功能 | 基于标题层级将长文档分割为文本块 |
| **input** | 输入内容 | content: Markdown文档, config: 最大tokens |
| **output** | 输出内容 | chunks: 文本块列表, tree: 层级树 |
| **use_cases** | 应用场景 | 处理长文档、构建RAG知识库、分析技术文档 |
| **related_skills** | 可关联的 skill | anchor-based-text-splitter |
| **ecommerce_scenarios** | 跨境电商场景 | 商品知识库构建、多语言内容处理、竞品分析 |
| **complexity** | 复杂度 | minimal/standard/complex |
| **dependencies** | 依赖项 | jieba/spacy/LLM API |
| **compatibility** | 兼容模型 | Claude/Kimi/Cursor/GPT(桥接)/MiniMax(桥接) |
| **quick_tip** | 一句话调用技巧 | 传入Markdown内容自动分块 |

## 枚举值定义

### business_domain（业务领域）

| 值 | 说明 | 典型 Skills |
|----|------|------------|
| 跨境电商 | 选品、Listing、市场分析、产品设计 | cbec-amazon-listing-expert, cbec-market-insight-selector, cbec-ai-product-designer |
| 知识工程 | 知识提取、融合、管理 | kee-mece-knowledge-extractor, kee-taxonomy-normalizer, kee-semantic-bucketer |
| 文档处理 | 文档分块、分割、转换 | kee-semantic-document-chunker, kee-anchor-based-text-splitter |
| 数据分析 | 语义分析、密度分析、相似度 | kee-semantic-density-analyzer, kee-semantic-bucketer, kee-knowledge-similarity-analyzer |
| Skill管理 | 评估、优化、验证、创建 | lute-skills-opt, lute-skills-eval, lute-skills-creator |
| LUTE Core | Skill工程化核心工具链 | lute-skills-creator, lute-skills-eval, lute-skills-opt |
| 通用工具 | 基础工具类 | kee-anchor-based-text-splitter |

### tech_type（技术类型）

| 值 | 说明 | 典型 Skills |
|----|------|------------|
| Parser | 解析/提取类 | kee-semantic-document-chunker, kee-mece-knowledge-extractor, kee-anchor-based-text-splitter |
| Transformer | 转换/标准化类 | kee-taxonomy-normalizer |
| Analyzer | 分析/评估类 | kee-semantic-density-analyzer, kee-semantic-bucketer, kee-knowledge-similarity-analyzer, lute-skills-eval |
| Optimizer | 优化/改进类 | lute-skills-opt |
| Orchestrator | 编排/创建类 | lute-skills-creator |
| ProductDesign | 产品设计类 | cbec-ai-product-designer, cbec-tech-pack-generator |
| ListingOptimization | Listing优化类 | cbec-amazon-listing-expert, cbec-etsy-seo-optimizer |
| MarketAnalysis | 市场分析类 | cbec-bestseller-pattern-analyzer, cbec-market-insight-selector, cbec-market-viability-auditor |
| MarketReport | 市场报告类 | cbec-category-sourcing-report, cbec-jungle-scout-analyzer |
| VoCAnalysis | 客户声音分析类 | cbec-customer-voice-analyzer |
| SEOOptimization | SEO优化类 | cbec-etsy-seo-optimizer |
| DataAnalysis | 数据分析类 | cbec-jungle-scout-analyzer, cbec-product-attribute-analyzer |
| BrandDesign | 品牌设计类 | cbec-logo-designer |
| ProductSelection | 选品类 | cbec-market-insight-selector, cbec-scenario-product-scout |
| FeasibilityAudit | 可行性审计类 | cbec-market-viability-auditor |
| AttributeAnalysis | 属性分析类 | cbec-product-attribute-analyzer |
| ScenarioScout | 场景侦察类 | cbec-scenario-product-scout |
| TechnicalDoc | 技术文档类 | cbec-tech-pack-generator |
| TrendAnalysis | 趋势分析类 | cbec-trend-timing-analyzer |
| Utility | 工具类 | kee-anchor-based-text-splitter |

### ecommerce_scenarios（跨境电商场景）

| 值 | 说明 | 适用 Skills |
|----|------|------------|
| **选品决策** | 新品方向评估、渠道选择 | cbec-market-insight-selector, cbec-scenario-product-scout |
| **市场分析** | 竞品分析、市场进入决策 | cbec-bestseller-pattern-analyzer, cbec-market-viability-auditor, cbec-jungle-scout-analyzer |
| **Listing优化** | 撰写高转化产品文案 | cbec-amazon-listing-expert, cbec-customer-voice-analyzer |
| **产品设计** | 生成设计方案、Tech Pack | cbec-ai-product-designer, cbec-tech-pack-generator |
| **VoC分析** | 整合多平台用户声音 | cbec-customer-voice-analyzer |
| **品牌策略** | Logo设计、视觉识别 | cbec-logo-designer, cbec-etsy-seo-optimizer |
| **趋势时机** | 进入时点判断 | cbec-trend-timing-analyzer |
| **商品知识库构建** | 从产品手册提取SKU知识 | kee-semantic-document-chunker, kee-mece-knowledge-extractor, kee-taxonomy-normalizer |
| **多语言内容处理** | 跨语言术语统一、翻译辅助 | kee-semantic-document-chunker, kee-taxonomy-normalizer, kee-anchor-based-text-splitter |
| **竞品分析** | 从竞品文档提取结构化信息 | kee-mece-knowledge-extractor, kee-semantic-density-analyzer, kee-knowledge-similarity-analyzer, cbec-bestseller-pattern-analyzer |
| **客服知识整理** | FAQ、SOP知识提取 | kee-mece-knowledge-extractor, kee-semantic-bucketer, kee-knowledge-similarity-analyzer |
| **市场报告分析** | 行业报告分块、密度分析 | kee-semantic-density-analyzer, kee-semantic-document-chunker, cbec-category-sourcing-report |
| **供应链文档处理** | 合同、规格书结构化 | kee-anchor-based-text-splitter, kee-semantic-document-chunker |
| **合规文档管理** | 法规、认证文档知识库 | kee-taxonomy-normalizer, kee-mece-knowledge-extractor |

### complexity（复杂度）

| 值 | 说明 | 典型 Skills |
|----|------|------------|
| minimal | 简单工具，无需配置 | cbec-category-sourcing-report, cbec-tech-pack-generator |
| standard | 标准复杂度，有明确步骤 | kee-anchor-based-text-splitter, kee-taxonomy-normalizer, kee-semantic-bucketer, cbec-market-viability-auditor, cbec-logo-designer, cbec-etsy-seo-optimizer, cbec-trend-timing-analyzer |
| complex | 复杂流程，多阶段处理 | kee-semantic-document-chunker, kee-mece-knowledge-extractor, kee-semantic-density-analyzer, kee-knowledge-similarity-analyzer, lute-skills-creator, lute-skills-eval, lute-skills-opt, cbec-amazon-listing-expert, cbec-bestseller-pattern-analyzer, cbec-customer-voice-analyzer, cbec-market-insight-selector, cbec-product-attribute-analyzer |

## CSV 格式规范

### 分隔符
- **字段分隔符**: 逗号 `,`
- **列表项分隔符**: 分号 `;`（字段内部的多项内容）

### 字段内容转义规则

| 场景 | 处理方式 | 示例 |
|------|---------|------|
| 字段值包含逗号 | 用双引号包裹整个字段 | `"content: Markdown文档; config: 参数"` |
| 字段值包含分号 | 直接保留 | `商品知识库构建:提取SKU; 多语言处理` |
| 字段值包含换行 | 替换为空格 | `第一行 第二行` |
| 字段值包含引号 | 转义为两个引号 | `"她说""你好"""` |

### 读取示例（Python）

```python
import csv

with open('skills_structure.csv', 'r', encoding='utf-8') as f:
    reader = csv.DictReader(f)
    for row in reader:
        # 分割列表项（使用分号分隔）
        use_cases = [x.strip() for x in row['use_cases'].split(';') if x.strip()]
        ecommerce = [x.strip() for x in row['ecommerce_scenarios'].split(';') if x.strip()]
        print(f"{row['name']}: {len(use_cases)} use cases, {len(ecommerce)} ecom scenarios")
```

### 原始问题与解决方案

**问题**: 原始 CSV 中某些字段值包含逗号（如列表分隔），导致：
- 解析时字段错位（第7列内容跑到第8列）
- 表格列数不一致
- 数据导入时出错

**解决方案**:
1. 字段值中的逗号替换为分号 `;`
2. 使用 Python csv 模块的 `QUOTE_MINIMAL` 策略
3. 换行符替换为空格

## 使用示例

### 1. 查看所有文档处理类 Skills

```csv
# 筛选条件: business_domain = 文档处理
tech_type,name,description,quick_tip
Parser,kee-semantic-document-chunker,智能文档分块...,直接传入Markdown内容...
Utility,kee-anchor-based-text-splitter,基于锚点的精确文本分割...,提供原文和锚点列表...
```

### 2. 查找适合商品知识库构建的 Skills

```csv
# 筛选条件: ecommerce_scenarios 包含 "商品知识库构建"
business_domain,name,ecommerce_scenarios
知识工程,kee-mece-knowledge-extractor,商品知识库构建:从手册提取SKU知识
文档处理,kee-semantic-document-chunker,商品知识库构建:将产品手册分块提取
知识工程,kee-taxonomy-normalizer,商品知识库构建:统一产品分类术语
```

### 3. 筛选兼容 Claude 的 Complex Skills

```csv
# 筛选条件: complexity = complex AND compatibility 包含 Claude
name,dependencies,quick_tip
semantic-document-chunker,python-Levenshtein/LLM API,直接传入Markdown...
mece-knowledge-extractor,jieba/spacy/LLM API,传入分块后的文本列表...
```

## 更新流程

### 新增 Skill 时

1. **运行同步脚本**（提取自动字段）
   ```bash
   cd /Users/pray/project/lute_skills_starlink/layout
   python3 scripts/sync_skills.py
   ```

2. **人工补充字段**（填充 [TODO] 项）
   - business_domain
   - tech_type
   - ecommerce_scenarios
   - quick_tip

3. **验证完整性**
   - 检查 name 是否与目录名一致
   - 检查 description 是否准确
   - 确认 related_skills 是否完整

### 修改 Skill 时

- 自动提取字段会从 SKILL.md 重新解析
- 手动字段保持不变（如果已填充）
- 如需更新手动字段，直接编辑 CSV

## 自动同步脚本

### 功能

`scripts/sync_skills.py` 自动完成：

1. 扫描 `../skills/` 目录下的所有 skill
2. 解析 `SKILL.md` 提取：
   - name（从 frontmatter）
   - description（从 frontmatter）
   - complexity（从 frontmatter）
   - compatibility（从 frontmatter）
   - core_function（从正文第一段）
   - input/output（从 Input/Output 节）
   - use_cases（从 When to Use）
   - dependencies（从 Dependencies）
   - related_skills（从 Dependencies 和相关引用）
3. 检测新增/变更
4. 自动填充基础字段
5. 标记 `[TODO]` 需要人工补充的字段

### 输出示例

```
🔍 Scanning skills directory...
Found 24 skill directories
  ✅ cbec-ai-product-designer
  ✅ cbec-amazon-listing-expert
  ✅ cbec-bestseller-pattern-analyzer
  ✅ cbec-category-sourcing-report
  ✅ cbec-customer-voice-analyzer
  ✅ cbec-etsy-seo-optimizer
  ✅ cbec-jungle-scout-analyzer
  ✅ cbec-logo-designer
  ✅ cbec-market-insight-selector
  ✅ cbec-market-viability-auditor
  ✅ cbec-product-attribute-analyzer
  ✅ cbec-scenario-product-scout
  ✅ cbec-tech-pack-generator
  ✅ cbec-trend-timing-analyzer
  ✅ kee-semantic-document-chunker
  ✅ kee-mece-knowledge-extractor
  ✅ kee-semantic-density-analyzer
  ✅ kee-taxonomy-normalizer
  ✅ kee-semantic-bucketer
  ✅ kee-knowledge-similarity-analyzer
  ✅ kee-anchor-based-text-splitter
  ✅ lute-skills-creator
  ✅ lute-skills-eval
  ✅ lute-skills-opt

📊 Summary:
  Total skills: 24
  CBEC: 14
  KEE: 7
  LUTE: 3
  New: 0
  Updated: 0

💾 Saved to: /Users/pray/project/lute_skills_starlink/layout/skills_structure.csv

📝 TODO items:
  - 0 business_domain
  - 0 tech_type
  - 0 ecommerce_scenarios
  - 0 quick_tip

✅ All fields are filled!
```

## 当前 Skills 清单（24个）

### 跨境电商 Skills（14个）

| 序号 | 名称 | 领域 | 类型 | 复杂度 |
|-----|------|------|------|-------|
| 1 | cbec-ai-product-designer | 跨境电商 | ProductDesign | standard |
| 2 | cbec-amazon-listing-expert | 跨境电商 | ListingOptimization | complex |
| 3 | cbec-bestseller-pattern-analyzer | 跨境电商 | MarketAnalysis | complex |
| 4 | cbec-category-sourcing-report | 跨境电商 | MarketReport | minimal |
| 5 | cbec-customer-voice-analyzer | 跨境电商 | VoCAnalysis | complex |
| 6 | cbec-etsy-seo-optimizer | 跨境电商 | SEOOptimization | standard |
| 7 | cbec-jungle-scout-analyzer | 跨境电商 | DataAnalysis | standard |
| 8 | cbec-logo-designer | 跨境电商 | BrandDesign | standard |
| 9 | cbec-market-insight-selector | 跨境电商 | ProductSelection | complex |
| 10 | cbec-market-viability-auditor | 跨境电商 | FeasibilityAudit | standard |
| 11 | cbec-product-attribute-analyzer | 跨境电商 | AttributeAnalysis | standard |
| 12 | cbec-scenario-product-scout | 跨境电商 | ScenarioScout | standard |
| 13 | cbec-tech-pack-generator | 跨境电商 | TechnicalDoc | standard |
| 14 | cbec-trend-timing-analyzer | 跨境电商 | TrendAnalysis | standard |

### 知识工程 Skills（7个）

| 序号 | 名称 | 领域 | 类型 | 复杂度 |
|-----|------|------|------|-------|
| 1 | kee-semantic-document-chunker | 文档处理 | Parser | complex |
| 2 | kee-mece-knowledge-extractor | 知识工程 | Parser | complex |
| 3 | kee-semantic-density-analyzer | 数据分析 | Analyzer | complex |
| 4 | kee-taxonomy-normalizer | 知识工程 | Transformer | standard |
| 5 | kee-semantic-bucketer | 知识工程 | Analyzer | standard |
| 6 | kee-knowledge-similarity-analyzer | 知识工程 | Analyzer | complex |
| 7 | kee-anchor-based-text-splitter | 文档处理 | Utility | standard |

### LUTE Core Skills（3个）

| 序号 | 名称 | 领域 | 类型 | 复杂度 |
|-----|------|------|------|-------|
| 1 | lute-skills-creator | Skill管理 | Orchestrator | complex |
| 2 | lute-skills-eval | Skill管理 | Analyzer | complex |
| 3 | lute-skills-opt | Skill管理 | Optimizer | complex |

---

**维护建议**: 每月运行一次 sync 脚本，检查是否有新增 skill 或字段变更。
