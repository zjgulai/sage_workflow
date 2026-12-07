---
name: kee-semantic-density-analyzer
description: |
  语义密度分析器，评估文本的知识密度。结合传统 NLP 特征提取与 LLM 校准，
  识别高价值内容区域。当用户需要评估文档质量、识别知识热点、
  筛选高质量内容、优化 RAG 检索时使用。
  触发词：语义密度、知识密度、内容评估、NLP分析、密度评分、热力图。
version: "1.0.0"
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
    limitations: ["LLM 校准需外部 API 调用"]
  minimax:
    status: "bridge"
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    text:
      type: string
      minLength: 1
  required:
  - text
output_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  description: Typed object envelope returned by the canonical core.py/run.py entrypoint; field-level refinements may narrow this baseline.
  properties:
    result: {}
    report_text:
      type: string
    output_file:
      type: string
runtime:
  allowed_tools:
  - filesystem.read
  - filesystem.write
  risk_level: low
  side_effects:
  - local_file_write
  approval_required: true
  network_access: denied
---

# Semantic Density Analyzer - 语义密度分析器

评估文本的知识密度，识别高价值内容。结合传统 NLP 特征（逻辑、实体、结构密度）与 LLM 校准，生成可解释的密度评分。

## When to Use / 何时使用

- 评估文档不同部分的知识密度
- 构建 RAG 系统时筛选高价值内容
- 生成知识热力图可视化
- 优化知识提取策略（密度高的区域提取更多 SKU）
- 长文档关键内容定位
- 内容质量评估与分级

## When Not to Use / 何时不该使用

- 文档很短（< 1000 tokens），无需密度分析
- 只需要简单关键词统计
- 实时流式处理（需要完整文档）
- 不需要区分内容价值的场景

## Core Workflow / 核心流程

### Phase 1: NLP 特征提取（内嵌 nlp-feature-extractor）

提取三个维度的 NLP 特征：

#### S_logic: 逻辑密度

识别文本中的逻辑连接词：

```python
LOGIC_PATTERNS = {
    'causal': ['因为', '所以', '因此', '于是', '由于', '导致', '引起'],
    'conditional': ['如果', '那么', '则', '假设', '假如'],
    'sequential': ['首先', '其次', '然后', '最后', '第[一二三四五]', '第一步'],
    'contrastive': ['虽然', '但是', '然而', '不过', '尽管'],
    'inferential': ['综上', '总之', '由此可见', '这意味着']
}

def calculate_logic_density(text: str, language: str = 'zh') -> float:
    total_logic = 0
    for category, patterns in LOGIC_PATTERNS[language].items():
        for pattern in patterns:
            total_logic += len(re.findall(pattern, text))
    return total_logic / total_words
```

#### S_entity: 实体密度

识别命名实体和技术术语：

```python
def calculate_entity_density(text: str, language: str = 'zh') -> float:
    if language == 'en':
        # 使用 spaCy NER
        doc = nlp(text)
        entities = len(doc.ents)
    else:
        # 中文：jieba 分词 + 专业术语词典
        words = jieba.lcut(text)
        technical_terms = load_technical_terms()
        entities = len([w for w in words if w in technical_terms])
    
    # 额外统计：数字、LaTeX 公式
    numbers = len(re.findall(r'\d+\.?\d*', text))
    latex = len(re.findall(r'\$\$?[\s\S]*?\$\$?', text))
    
    return (entities + numbers * 0.5 + latex * 2) / total_words
```

#### S_struct: 结构密度

识别结构化内容：

```python
STRUCT_PATTERNS = [
    (r'^[\s]*[-*•]\s+', 'list_item'),      # 列表项
    (r'\|.*\|.*\|', 'table'),                # 表格
    (r'```[\s\S]*?```', 'code_block'),       # 代码块
    (r'\$\$?[\s\S]*?\$\$', 'latex'),         # LaTeX
    (r'^\d+\.\s+', 'numbered_list'),         # 编号列表
]

def calculate_struct_density(text: str) -> float:
    struct_count = 0
    for pattern, _ in STRUCT_PATTERNS:
        struct_count += len(re.findall(pattern, text, re.MULTILINE))
    return struct_count / total_words
```

### Phase 2: 基础评分计算

```python
def calculate_base_score(text: str, language: str) -> dict:
    s_logic = calculate_logic_density(text, language)
    s_entity = calculate_entity_density(text, language)
    s_struct = calculate_struct_density(text)
    
    # 初始等权重
    base_score = (s_logic + s_entity + s_struct) / 3
    
    return {
        's_logic': s_logic,
        's_entity': s_entity,
        's_struct': s_struct,
        'base_score': base_score
    }
```

### Phase 3: LLM 校准（内嵌 llm-score-calibrator）

#### 3.1 分层采样

按基础评分分层，确保样本覆盖各种密度水平：

```python
def stratified_sample(chunks: list, n_samples: int = 15) -> list:
    # 按基础评分排序
    sorted_chunks = sorted(chunks, key=lambda x: x['base_score'])
    
    # 分层：低(0-33%)、中(33-66%)、高(66-100%)
    n_per_layer = n_samples // 3
    
    low = sorted_chunks[:len(sorted_chunks)//3]
    mid = sorted_chunks[len(sorted_chunks)//3:2*len(sorted_chunks)//3]
    high = sorted_chunks[2*len(sorted_chunks)//3:]
    
    samples = (
        random.sample(low, min(n_per_layer, len(low))) +
        random.sample(mid, min(n_per_layer, len(mid))) +
        random.sample(high, min(n_per_layer, len(high)))
    )
    
    return samples
```

#### 3.2 LLM 评分

使用 DeepSeek-R1 或类似模型评估"含金量"：

```python
LLM_CALIBRATION_PROMPT = '''
评估以下文本片段的"知识含金量"（0-100分）。

评分标准：
- 90-100: 核心知识、关键公式、重要定义
- 70-89: 详细解释、示例说明、推导过程
- 50-69: 一般性描述、背景信息
- 30-49: 过渡性内容、重复说明
- 0-29: 无关内容、填充文本

考虑因素：
1. 是否包含可执行的知识（公式、步骤、规则）？
2. 是否值得转化为 Skill？
3. 信息密度和实用价值

文本：
{chunk_content}

输出格式：
```json
{{
  "gold_score": 75,
  "reasoning": "简要理由",
  "confidence": 0.9
}}
```
'''
```

#### 3.3 线性回归校准

```python
from sklearn.linear_model import LinearRegression

def calibrate_weights(samples: list) -> dict:
    # 构建特征矩阵
    X = [[s['s_logic'], s['s_entity'], s['s_struct']] for s in samples]
    y = [s['llm_score'] for s in samples]
    
    # 线性回归
    model = LinearRegression()
    model.fit(X, y)
    
    return {
        'w_logic': model.coef_[0],
        'w_entity': model.coef_[1],
        'w_struct': model.coef_[2],
        'intercept': model.intercept_,
        'r2_score': model.score(X, y)
    }
```

### Phase 4: 最终评分与可视化

```python
def calculate_final_score(chunk: dict, weights: dict) -> float:
    score = (
        weights['w_logic'] * chunk['s_logic'] +
        weights['w_entity'] * chunk['s_entity'] +
        weights['w_struct'] * chunk['s_struct'] +
        weights['intercept']
    )
    return max(0, min(100, score))  # 归一化到 0-100
```

## Input / 输入

```python
{
    "chunks": [                  # 文本块列表
        {
            "id": str,
            "content": str,
            "metadata": dict       # 可选附加信息
        }
    ],
    "config": {
        "language": str,         # "zh" | "en"
        "calibrate": bool,       # 是否使用 LLM 校准
        "llm_model": str,        # 校准用模型
        "sample_size": int,      # 校准样本数（默认 15）
        "visualize": bool        # 是否生成热力图
    }
}
```

## Configuration / 配置

```python
DEFAULT_CONFIG = {
    "language": "zh",
    "chars_per_token": 2.0,      # 中文 2，英文 4
    "calibrate": True,
    "sample_size": 15,           # 校准样本数
    "min_samples_for_calibration": 10,
    "visualize": True
}
```

## Embedded Components / 内嵌组件

### nlp-feature-extractor
- 逻辑密度计算
- 实体密度计算（支持中英文不同策略）
- 结构密度计算

### llm-score-calibrator
- 分层采样
- LLM 评分调用
- 线性回归权重校准

## References / 参考

- `references/nlp-features.md` - NLP 特征提取详解
- `references/llm-calibration.md` - LLM 校准方法
- `references/visualization.md` - 热力图生成
