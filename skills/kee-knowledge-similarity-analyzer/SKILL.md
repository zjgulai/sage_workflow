---
name: kee-knowledge-similarity-analyzer
description: |
  知识相似度分析器，从多维度计算知识单元的相似度。
  支持 Anchor（场景）、Logic（执行）、Outcome（结果）三维评估，
  识别重复、冲突、独立关系。
  当用户需要去重知识库、检测冲突、合并相似知识、
  建立知识关联时使用。
  触发词：知识相似度、重复检测、冲突检测、多维相似度、SKU对比。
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
    limitations: ["需要嵌入模型 API"]
  minimax:
    status: "bridge"
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    sku:
      type: object
      additionalProperties: true
  required:
  - sku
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

# Knowledge Similarity Analyzer - 知识相似度分析器

从 Anchor（应用场景）、Logic（执行逻辑）、Outcome（输出结果）三个维度计算知识单元（SKU）的相似度，识别重复、冲突、独立关系。

## When to Use / 何时使用

- 知识库去重与合并
- 检测知识冲突（同场景不同输出）
- 建立知识单元间的关联
- 知识融合前的相似度评估
- 构建知识图谱的边关系

## When Not to Use / 何时不该使用

- SKU 数量很少（可直接人工审查）
- 无需细粒度关系分类（只需二值相似）
- 没有嵌入模型 API 访问权限
- 实时性要求高

## Core Workflow / 核心流程

### Step 1: 特征准备

提取用于相似度计算的特征：

```python
def extract_similarity_features(sku: dict) -> dict:
    """提取相似度计算特征"""
    return {
        'anchor': {
            'objects': ' '.join(sku['context']['applicable_objects']),
            'trigger': sku['trigger']['condition_logic']
        },
        'logic': sku['core_logic']['execution_body'],
        'outcome': {
            'type': sku['output']['output_type'],
            'template': sku['output']['result_template']
        }
    }
```

### Step 2: 嵌入向量生成

使用 BGE-M3 生成语义嵌入：

```python
class EmbeddingClient:
    """BGE-M3 嵌入客户端"""
    
    def __init__(self):
        self.model = "Pro/BAAI/bge-m3"
        self.api_url = "https://api.siliconflow.cn/v1/embeddings"
    
    def embed(self, texts: list[str]) -> list[list[float]]:
        response = requests.post(
            self.api_url,
            headers={"Authorization": f"Bearer {API_KEY}"},
            json={
                "model": self.model,
                "input": texts,
                "encoding_format": "float"
            }
        )
        return [item['embedding'] for item in response.json()['data']]
```

### Step 3: 多维度相似度计算

#### S_anchor: 场景相似度

```python
def calculate_anchor_similarity(sku1: dict, sku2: dict) -> float:
    """
    Anchor 相似度 = 对象 Jaccard + Trigger 余弦
    """
    # 对象 Jaccard
    objects1 = set(sku1['context']['applicable_objects'])
    objects2 = set(sku2['context']['applicable_objects'])
    jaccard = len(objects1 & objects2) / len(objects1 | objects2) if objects1 or objects2 else 0
    
    # Trigger 嵌入余弦
    trigger_emb1 = embed(sku1['trigger']['condition_logic'])
    trigger_emb2 = embed(sku2['trigger']['condition_logic'])
    cosine_sim = cosine_similarity(trigger_emb1, trigger_emb2)
    
    return 0.5 * jaccard + 0.5 * cosine_sim
```

#### S_logic: 执行逻辑相似度

```python
def calculate_logic_similarity(sku1: dict, sku2: dict) -> float:
    """
    Logic 相似度 = Execution body 嵌入余弦
    """
    logic_emb1 = embed(sku1['core_logic']['execution_body'])
    logic_emb2 = embed(sku2['core_logic']['execution_body'])
    
    return cosine_similarity(logic_emb1, logic_emb2)
```

#### S_outcome: 输出相似度

```python
def calculate_outcome_similarity(sku1: dict, sku2: dict) -> float:
    """
    Outcome 相似度 = Output type 相同性 + Result 嵌入余弦
    """
    # Type 相同性
    type_match = 1.0 if sku1['output']['output_type'] == sku2['output']['output_type'] else 0.0
    
    # Result template 嵌入
    result_emb1 = embed(sku1['output']['result_template'])
    result_emb2 = embed(sku2['output']['result_template'])
    cosine_sim = cosine_similarity(result_emb1, result_emb2)
    
    return 0.3 * type_match + 0.7 * cosine_sim
```

### Step 4: 关系分类（内嵌 knowledge-conflict-resolver）

基于三维度相似度分类关系：

```python
# 阈值
HIGH_THRESHOLD = 0.7
LOW_THRESHOLD = 0.3

def classify_relationship(similarities: dict) -> str:
    """
    基于相似度分类 SKU 关系
    
    Returns: 'DUPLICATE' | 'CONFLICT' | 'INDEPENDENT' | 'RELATED'
    """
    s_anchor = similarities['s_anchor']
    s_logic = similarities['s_logic']
    s_outcome = similarities['s_outcome']
    
    # DUPLICATE: 高场景 + 高逻辑 + 高输出 = 重复，需合并
    if s_anchor > HIGH_THRESHOLD and s_logic > HIGH_THRESHOLD and s_outcome > HIGH_THRESHOLD:
        return 'DUPLICATE'
    
    # CONFLICT: 高场景 + 低输出 = 冲突，需分支
    if s_anchor > HIGH_THRESHOLD and s_outcome < LOW_THRESHOLD:
        return 'CONFLICT'
    
    # INDEPENDENT: 低场景 = 无关
    if s_anchor < LOW_THRESHOLD:
        return 'INDEPENDENT'
    
    # RELATED: 其他情况 = 相关但可共存
    return 'RELATED'
```

### Step 5: 冲突解决（内嵌组件）

对于检测到的重复和冲突，执行解决策略：

#### 5.1 重复合并 (Merge)

```python
def merge_duplicates(sku1: dict, sku2: dict) -> dict:
    """合并两个重复的 SKU"""
    prompt = '''
    合并以下两个重复的 SKU，保留所有独特信息：
    
    SKU 1: {sku1_json}
    SKU 2: {sku2_json}
    
    要求：
    1. execution_body 整合两个版本的所有细节
    2. constraints 合并为并集
    3. 保留更具体的 trigger
    4. 合并 domain_tags
    
    输出合并后的 SKU JSON。
    '''
    
    # 调用 LLM 生成合并后的 SKU
    merged = llm_merge(prompt)
    merged['metadata']['merged_from'] = [sku1['metadata']['uuid'], sku2['metadata']['uuid']]
    
    return merged
```

#### 5.2 冲突分支 (Branch)

```python
def branch_conflicts(sku1: dict, sku2: dict) -> dict:
    """为冲突 SKU 创建分支逻辑"""
    prompt = '''
    以下两个 SKU 针对相似场景但输出冲突：
    
    SKU 1: {sku1_json}
    SKU 2: {sku2_json}
    
    任务：
    1. 识别区分条件（何时用 SKU 1，何时用 SKU 2）
    2. 创建清晰的 IF-ELSE 逻辑
    3. 输出合并后的分支 SKU
    
    输出格式：
    {
      "branched_sku": {...},
      "differentiating_conditions": "..."
    }
    '''
    
    branched = llm_branch(prompt)
    branched['metadata']['branched_from'] = [sku1['metadata']['uuid'], sku2['metadata']['uuid']]
    
    return branched
```

## Input / 输入

```python
{
    "skus": list[dict],          # SKU 列表（通常已分桶）
    "buckets": list[dict],       # 桶信息（可选，限制比较范围）
    "config": {
        "high_threshold": float,     # 高相似度阈值，默认 0.7
        "low_threshold": float,      # 低相似度阈值，默认 0.3
        "embedding_model": str,      # 嵌入模型
        "batch_size": int,           # 嵌入批大小
        "resolve_conflicts": bool    # 是否执行冲突解决
    }
}
```

## Configuration / 配置

```python
DEFAULT_CONFIG = {
    "high_threshold": 0.7,
    "low_threshold": 0.3,
    "embedding_model": "Pro/BAAI/bge-m3",
    "batch_size": 32,
    "rate_limit": 1.0,           # 嵌入 API 调用间隔
    "resolve_conflicts": True,
    "within_buckets_only": True  # 只在桶内比较
}
```

## Embedded Components / 内嵌组件

### knowledge-conflict-resolver
- 重复 SKU 合并（Merge）
- 冲突 SKU 分支（Branch）
- 非破坏性处理（标记 deprecated）

## References / 参考

- `references/multi-dimensional-similarity.md` - 多维相似度理论
- `references/embedding-models.md` - 嵌入模型选择
- `references/conflict-resolution.md` - 冲突解决策略
