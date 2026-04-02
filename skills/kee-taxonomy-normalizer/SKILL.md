---
name: kee-taxonomy-normalizer
description: |
  术语标准化器，统一多来源数据中的术语表达。
  支持严格模式（仅合并完全相同的概念）和灵活模式（合并同义词、语言变体）。
  当用户需要整合多来源知识、统一术语表达、解决同义词问题、
  构建受控词表时使用。
  触发词：术语标准化、标签归一化、同义词合并、受控词表、taxonomy。
version: "1.0.0"
complexity: "standard"
compatibility:
  claude:
    status: "native"
  kimi:
    status: "native"
  cursor:
    status: "native"
  gpt:
    status: "native"
  minimax:
    status: "native"
---

# Taxonomy Normalizer - 术语标准化器

统一多来源数据中的术语表达，解决"财务分析"、"financial analysis"、"Financial Analysis"实际指同一概念的问题。支持严格/灵活两种标准化策略。

## When to Use / 何时使用

- 整合多来源知识库时的术语统一
- 解决同义词、变体词问题
- 构建领域受控词表（Controlled Vocabulary）
- 多语言术语对齐（中英文统一）
- 知识融合前的预处理步骤
- 提升检索效果的语义归一化

## When Not to Use / 何时不该使用

- 术语已经高度统一
- 需要保留原始术语变体（如方言研究）
- 实时流式处理（需要批量处理）
- 不需要语义理解的简单大小写统一

## Core Workflow / 核心流程

### Step 1: 术语收集

从所有 SKU 中提取需要标准化的字段：

```python
def collect_terms(skus: list, fields: list) -> dict:
    """
    从 SKU 列表中提取术语
    
    fields: 要标准化的字段列表
        - 'applicable_objects': 适用对象（严格）
        - 'domain_tags': 领域标签（灵活）
    """
    terms = {field: set() for field in fields}
    
    for sku in skus:
        for field in fields:
            if field == 'applicable_objects':
                terms[field].update(sku['context']['applicable_objects'])
            elif field == 'domain_tags':
                terms[field].update(sku['custom_attributes'].get('domain_tags', []))
    
    return {k: list(v) for k, v in terms.items()}
```

### Step 2: 策略选择

根据字段类型选择标准化策略：

```python
STRATEGIES = {
    'applicable_objects': 'STRICT',   # 严格：仅合并 100% 相同概念
    'domain_tags': 'FLEXIBLE'         # 灵活：合并同义词、变体
}
```

### Step 3: LLM 标准化

#### 3.1 严格模式（Objects）

```python
STRICT_NORMALIZATION_PROMPT = '''
标准化以下对象名称列表。

**严格规则**:
- 只有 100% 相同的概念才合并
- 细微差异视为不同概念
- 保持专业性

**示例**:
- ❌ "财务报表" ≠ "财务分析"（不同概念）
- ❌ "流动资产" ≠ "固定资产"（不同概念）
- ✅ "财务报表" = "财务报表"（完全相同）
- ✅ "Current Ratio" = "current ratio"（大小写变体）

**待标准化列表**:
{terms_list}

**输出格式**:
```json
{
  "mappings": {
    "原始术语": "标准术语",
    ...
  },
  "groupings": [
    ["合并为同一标准的术语列表"],
    ...
  ]
}
```

只返回 JSON，无其他文本。
'''
```

#### 3.2 灵活模式（Tags）

```python
FLEXIBLE_NORMALIZATION_PROMPT = '''
标准化以下标签列表。

**灵活规则**:
- 同义词可以合并
- 语言变体可以合并（中英文）
- 大小写不敏感
- 单复数可以合并

**示例**:
- ✅ "财务分析" = "financial analysis" = "Financial Analysis"
- ✅ "ratio" = "ratios"
- ✅ "ROI" = "Return on Investment" = "投资回报率"
- ❌ "财务分析" ≠ "财务预测"（不同概念）

**待标准化列表**:
{terms_list}

**输出格式**:
```json
{
  "mappings": {
    "原始术语": "标准术语",
    ...
  },
  "groupings": [
    ["合并为同一标准的术语列表"],
    ...
  ]
}
```

只返回 JSON，无其他文本。
'''
```

### Step 4: 映射应用

```python
def apply_normalization(skus: list, mappings: dict) -> list:
    """将标准化映射应用到所有 SKU"""
    normalized_skus = []
    
    for sku in skus:
        normalized = copy.deepcopy(sku)
        
        # 标准化 applicable_objects
        if 'applicable_objects' in mappings:
            normalized['context']['applicable_objects'] = [
                mappings['applicable_objects'].get(obj, obj)
                for obj in sku['context']['applicable_objects']
            ]
        
        # 标准化 domain_tags
        if 'domain_tags' in mappings:
            tags = sku['custom_attributes'].get('domain_tags', [])
            normalized['custom_attributes']['domain_tags'] = [
                mappings['domain_tags'].get(tag, tag)
                for tag in tags
            ]
        
        normalized_skus.append(normalized)
    
    return normalized_skus
```

### Step 5: 冲突检测

```python
def detect_conflicts(mappings: dict) -> list:
    """检测映射中的潜在冲突"""
    conflicts = []
    
    # 检查多对一映射（正常）
    # 检查一对多映射（冲突）
    reverse_map = {}
    for original, standard in mappings.items():
        if standard in reverse_map:
            reverse_map[standard].append(original)
        else:
            reverse_map[standard] = [original]
    
    # 标记可疑的一对多
    for standard, originals in reverse_map.items():
        if len(originals) > 3:  # 超过3个来源合并，需要审查
            conflicts.append({
                'standard': standard,
                'originals': originals,
                'type': 'suspicious_merge'
            })
    
    return conflicts
```

## Input / 输入

```python
{
    "skus": [                    # SKU 列表
        {
            "metadata": {...},
            "context": {
                "applicable_objects": list[str],
                "prerequisites": list[str],
                "constraints": list[str]
            },
            "custom_attributes": {
                "domain_tags": list[str],
                ...
            }
        }
    ],
    "config": {
        "fields": list[str],     # 要标准化的字段
        "strategies": dict,      # 字段 -> 策略映射
        "language": str,         # 主要语言
        "case_sensitive": bool   # 大小写敏感
    }
}
```

## Output / 输出

```python
{
    "mappings": {                # 标准化映射表
        "field_name": {
            "原始术语": "标准术语",
            ...
        }
    },
    "statistics": {
        "total_terms": int,      # 原始术语总数
        "unique_terms": int,     # 标准化后术语数
        "reduction_rate": float  # 缩减率
    },
    "conflicts": [               # 检测到的冲突
        {
            "type": str,
            "standard": str,
            "originals": list[str]
        }
    ],
    "normalized_skus": list     # 标准化后的 SKU 列表
}
```

## Configuration / 配置

```python
DEFAULT_CONFIG = {
    "fields": ["applicable_objects", "domain_tags"],
    "strategies": {
        "applicable_objects": "STRICT",
        "domain_tags": "FLEXIBLE",
        "prerequisites": "STRICT",
        "constraints": "STRICT"
    },
    "language": "zh",
    "case_sensitive": False,
    "min_term_frequency": 1      # 最小出现次数才标准化
}
```

## Usage Example / 使用示例

```python
from taxonomy_normalizer import TaxonomyNormalizer

normalizer = TaxonomyNormalizer(config={
    "fields": ["applicable_objects", "domain_tags"],
    "strategies": {
        "applicable_objects": "STRICT",
        "domain_tags": "FLEXIBLE"
    }
})

result = normalizer.normalize(skus=sku_list)

# 查看映射
print("标准化映射:")
for field, mapping in result["mappings"].items():
    print(f"\n{field}:")
    for original, standard in mapping.items():
        if original != standard:
            print(f"  {original} -> {standard}")

# 使用标准化后的 SKU
normalized_skus = result["normalized_skus"]
```

## References / 参考

- `references/normalization-strategies.md` - 标准化策略详解
- `examples/multi-language.md` - 多语言标准化示例

## Definition of Done / 完成标准

- [ ] 支持严格/灵活两种模式
- [ ] 中英文术语统一
- [ ] 冲突检测准确率 > 90%
- [ ] 缩减率可配置
- [ ] 映射表可导出/复用
- [ ] 通过 Iron Law Testing

## Methodology Audit / 方法论审计

### Skill Type
**Technique** - 有明确步骤的技术方法

本 Skill 提供一套术语标准化技术，解决多源知识整合中的术语不一致问题。

### Competitive Moat / 竞争壁垒

| 壁垒类型 | 具体体现 |
|---------|---------|
| **行业洞察** | 从 pdf2skills 项目中提炼：不同来源的知识库术语表达各异（"财务分析" vs "financial analysis"），需要区分严格标准化（适用对象）和灵活标准化（领域标签） |
| **失败案例** | 常见错误：过度合并（将"财务分析"和"财务预测"合并）或合并不足（"财务分析"和"financial analysis"视为不同）；STRICT/FLEXIBLE 双策略模式解决此问题 |
| **反共识框架** | 行业通常使用单一策略（全严格或全灵活），本 Skill 提出按字段选择策略的模式 |

### Homogenization Check / 同质化检测

- ❌ 非教科书式流程（术语标准化虽有通用方法，但按字段选择策略是领域特定设计）
- ❌ 非通用 AI 步骤（需要理解字段语义差异）
- ✅ 包含判断逻辑（策略选择、冲突检测）
- ✅ 有行业语境（从知识工程实践提炼）
