---
name: kee-semantic-bucketer
description: |
  语义分桶器，基于标签重叠度将知识单元分组。
  使用 Union-Find 算法处理传递关系，支持大桶递归细分。
  当用户需要组织大量知识单元、发现知识聚类、
  准备批量处理时使用。
  触发词：语义分桶、知识分组、自动聚类、标签分组、bucketing。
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
    status: "native"
  minimax:
    status: "native"
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    skus:
      type: array
      items:
        type: object
    config:
      type: object
      additionalProperties: true
  required:
  - skus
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

# Semantic Bucketer - 语义分桶器

基于标签重叠度将知识单元（SKU）分组，使用 Union-Find 算法高效处理传递关系。支持自适应阈值和大桶递归细分。

## When to Use / 何时使用

- 大量 SKU 需要组织为逻辑分组
- 准备批量处理（如 Skill 生成）
- 发现知识聚类模式
- 构建层次化知识目录
- 后续相似度计算的前置步骤

## When Not to Use / 何时不该使用

- SKU 数量很少（< 10），无需分组
- 已有明确的分组规则
- 需要精确语义相似度（使用向量聚类）
- 实时性要求高（需要批量计算）

## Core Workflow / 核心流程

### Step 1: 特征提取

从 SKU 提取分桶特征：

```python
def extract_features(sku: dict) -> set:
    """提取 SKU 的分桶特征"""
    features = set()
    
    # 适用对象
    features.update(sku['context']['applicable_objects'])
    
    # 领域标签
    features.update(sku['custom_attributes'].get('domain_tags', []))
    
    # 逻辑类型
    features.add(f"type:{sku['core_logic']['logic_type']}")
    
    return features
```

### Step 2: 相似度计算

计算两个 SKU 的标签重叠度：

```python
def calculate_overlap(sku1: dict, sku2: dict) -> float:
    """
    计算两个 SKU 的标签重叠度
    使用较小集合为分母（不对称相似度）
    """
    features1 = extract_features(sku1)
    features2 = extract_features(sku2)
    
    if not features1 or not features2:
        return 0.0
    
    intersection = len(features1 & features2)
    min_size = min(len(features1), len(features2))
    
    return intersection / min_size if min_size > 0 else 0.0
```

### Step 3: Union-Find 分组

```python
class UnionFind:
    """并查集实现"""
    
    def __init__(self, n: int):
        self.parent = list(range(n))
        self.rank = [0] * n
    
    def find(self, x: int) -> int:
        if self.parent[x] != x:
            self.parent[x] = self.find(self.parent[x])  # 路径压缩
        return self.parent[x]
    
    def union(self, x: int, y: int):
        px, py = self.find(x), self.find(y)
        if px == py:
            return
        # 按秩合并
        if self.rank[px] < self.rank[py]:
            px, py = py, px
        self.parent[py] = px
        if self.rank[px] == self.rank[py]:
            self.rank[px] += 1

def bucket_skus(skus: list, threshold: float) -> dict:
    """基于相似度阈值分桶"""
    n = len(skus)
    uf = UnionFind(n)
    
    # 计算所有配对相似度
    for i in range(n):
        for j in range(i + 1, n):
            overlap = calculate_overlap(skus[i], skus[j])
            if overlap >= threshold:
                uf.union(i, j)
    
    # 收集分组
    buckets = {}
    for i in range(n):
        root = uf.find(i)
        if root not in buckets:
            buckets[root] = []
        buckets[root].append(i)
    
    return buckets
```

### Step 4: 大桶细分（可选）

```python
def refine_large_buckets(buckets: dict, skus: list, max_size: int) -> dict:
    """递归细分过大的桶"""
    refined = {}
    
    for bucket_id, indices in buckets.items():
        if len(indices) <= max_size:
            refined[bucket_id] = indices
        else:
            # 提高阈值重新分桶
            sub_skus = [skus[i] for i in indices]
            sub_buckets = bucket_skus(sub_skus, threshold * 1.5)
            
            # 合并到结果
            for sub_indices in sub_buckets.values():
                new_id = len(refined)
                refined[new_id] = [indices[i] for i in sub_indices]
    
    return refined
```

## Input / 输入

```python
{
    "skus": list[dict],          # SKU 列表
    "config": {
        "threshold": float,      # 重叠度阈值 (0-1)，默认 0.5
        "max_bucket_size": int,  # 最大桶大小，默认 32
        "refine_large": bool,    # 是否细分大桶
        "features": list[str]    # 使用的特征字段
    }
}
```

## Output / 输出

```python
{
    "buckets": [
        {
            "bucket_id": str,
            "sku_uuids": list[str],
            "size": int,
            "shared_features": list[str],  # 桶内共享的特征
            "feature_union": list[str],    # 所有特征的并集
            "cohesion": float              # 桶内聚度
        }
    ],
    "statistics": {
        "total_skus": int,
        "total_buckets": int,
        "avg_bucket_size": float,
        "max_bucket_size": int,
        "singletons": int               # 单元素桶数量
    }
}
```

## Algorithm Complexity / 算法复杂度

- **时间**: O(n² × f)，n 为 SKU 数量，f 为特征数量
- **空间**: O(n)，Union-Find 结构
- **优化**: 对大量 SKU 可先进行倒排索引预筛选

## Configuration / 配置

```python
DEFAULT_CONFIG = {
    "threshold": 0.5,            # 50% 重叠度
    "max_bucket_size": 32,
    "refine_large": True,
    "features": ["applicable_objects", "domain_tags", "logic_type"],
    "min_bucket_size": 1
}
```

## Usage Example / 使用示例

```python
from semantic_bucketer import SemanticBucketer

bucketer = SemanticBucketer(config={
    "threshold": 0.5,
    "max_bucket_size": 32
})

result = bucketer.bucket(skus=sku_list)

# 查看分桶结果
for bucket in result["buckets"]:
    print(f"Bucket {bucket['bucket_id']}: {bucket['size']} SKUs")
    print(f"  Shared: {bucket['shared_features']}")
```

## References / 参考

- `references/union-find.md` - 并查集算法详解
- `references/bucket-refinement.md` - 大桶细分策略

## Definition of Done / 完成标准

- [ ] Union-Find 正确性验证
- [ ] 支持大桶递归细分
- [ ] 桶内 SKU 数量分布合理
- [ ] 1000+ SKU 处理时间 < 5 秒
- [ ] 通过 Iron Law Testing

## Methodology Audit / 方法论审计

### Skill Type
**Technique** - 有明确步骤的技术方法

本 Skill 提供一套高效的知识单元分组技术，解决大规模 SKU 的组织问题。

### Competitive Moat / 竞争壁垒

| 壁垒类型 | 具体体现 |
|---------|---------|
| **行业洞察** | 从 pdf2skills 项目中提炼：简单聚类（如 K-Means）不适合知识分组，因为需要处理传递关系；Union-Find 是更优解 |
| **失败案例** | 常见错误：使用层次聚类导致计算复杂度高（O(n² log n)）；Union-Find 将复杂度降至 O(n² α(n)) ≈ O(n²) |
| **反共识框架** | 行业常用向量聚类（如 DBSCAN），本 Skill 提出标签重叠 + Union-Find 的模式，更适合结构化知识 |

### Homogenization Check / 同质化检测

- ❌ 非教科书式流程（虽有 Union-Find 算法，但与知识分组结合是领域特定应用）
- ❌ 非通用 AI 步骤（需要理解 SKU 结构和标签系统）
- ✅ 包含判断逻辑（阈值选择、桶大小控制）
- ✅ 有行业语境（从知识工程实践提炼）
