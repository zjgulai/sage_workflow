---
name: kee-anchor-based-text-splitter
description: |
  基于锚点的精确文本分割，使用模糊匹配定位锚点位置，支持 OCR 错误容错。
  当用户需要精确分割文本、处理 OCR 后的文档、基于标记点拆分内容、
  需要保持原文完整性时使用。
  触发词：锚点分割、文本分割、模糊匹配、精确切分、OCR容错。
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
  required:
  - params
  properties:
    params:
      type: object
      additionalProperties: true
      required:
      - content
      - anchors
      properties:
        content:
          type: string
          minLength: 1
        anchors:
          type: array
          minItems: 1
          items:
            type: object
        threshold:
          type: number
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

# Anchor-Based Text Splitter - 锚点文本分割器

基于用户提供的锚点（原文中的标记片段），在原文中精确定位并分割文本。使用 Levenshtein 距离进行模糊匹配，支持 OCR 识别错误的容错处理。

## When to Use / 何时使用

- 需要根据标记点精确分割文本
- 处理 OCR 后的文档（可能存在识别错误）
- 实现"锚点标记 → 精确分割"的工作流程
- 保持原文完整性，避免 LLM 幻觉
- 分割长文本为多个逻辑块

## When Not to Use / 何时不该使用

- 简单固定长度切分（不需要锚点）
- 文档无明确标记点或结构
- 需要语义理解的分割（使用语义分块器）
- 锚点可能在原文中多次出现（需要更复杂的消歧）

## Core Workflow / 核心流程

### Step 1: 锚点验证

检查每个锚点的有效性：
- 锚点非空
- 锚点长度合理（≥ 5 字符）
- 无重复锚点

### Step 2: 锚点定位

对每个锚点在原文中定位：

**2.1 精确匹配**
```python
position = content.find(anchor)
if position != -1:
    return position
```

**2.2 模糊匹配**（精确匹配失败时）
```python
def fuzzy_find(content: str, anchor: str, threshold: float = 0.33) -> int:
    anchor_len = len(anchor)
    best_pos = -1
    best_distance = float('inf')
    max_allowed_dist = int(anchor_len * threshold)
    
    for i in range(len(content) - anchor_len + 1):
        window = content[i:i + anchor_len]
        dist = levenshtein_distance(anchor, window)
        
        if dist < best_distance and dist <= max_allowed_dist:
            best_distance = dist
            best_pos = i
    
    return best_pos
```

### Step 3: 分割执行

基于定位的位置进行分割：

```python
def split_by_positions(content: str, positions: list[int]) -> list[str]:
    # 添加起始和结束位置
    all_positions = [0] + sorted(positions) + [len(content)]
    
    chunks = []
    for i in range(len(all_positions) - 1):
        start = all_positions[i]
        end = all_positions[i + 1]
        chunk = content[start:end].strip()
        if chunk:  # 过滤空块
            chunks.append(chunk)
    
    return chunks
```

### Step 4: 结果验证

验证分割结果：
- 所有锚点都被成功定位
- 分割后的块非空
- 拼接后与原内容一致（完整性检查）

## Input / 输入

```python
{
    "content": str,              # 原文内容
    "anchors": [                 # 锚点列表
        {
            "text": str,         # 锚点文本
            "description": str   # 可选：锚点描述
        }
    ],
    "config": {
        "fuzzy_threshold": float,    # 模糊匹配阈值 (0-1)，默认 0.33
        "case_sensitive": bool,      # 大小写敏感，默认 False
        "allow_overlap": bool        # 允许重叠锚点，默认 False
    }
}
```

## Output / 输出

```python
{
    "chunks": [                  # 分割后的文本块
        {
            "index": int,        # 块序号
            "content": str,      # 块内容
            "start_pos": int,    # 在原文中的起始位置
            "end_pos": int       # 在原文中的结束位置
        }
    ],
    "anchor_results": [          # 每个锚点的定位结果
        {
            "anchor": str,       # 原始锚点文本
            "found": bool,       # 是否找到
            "position": int,     # 找到的位置（-1 表示未找到）
            "match_type": str,   # "exact" | "fuzzy" | "not_found"
            "distance": int      # 编辑距离（模糊匹配时）
        }
    ],
    "verification": {            # 验证结果
        "all_anchors_found": bool,
        "concatenation_check": bool,  # 拼接后是否等于原文
        "empty_chunks": int           # 空块数量
    }
}
```

## Algorithm Details / 算法细节

### Levenshtein 距离

计算两个字符串之间的最小编辑距离（插入、删除、替换）。

```python
def levenshtein_distance(s1: str, s2: str) -> int:
    if len(s1) < len(s2):
        return levenshtein_distance(s2, s1)
    
    if len(s2) == 0:
        return len(s1)
    
    previous_row = range(len(s2) + 1)
    for i, c1 in enumerate(s1):
        current_row = [i + 1]
        for j, c2 in enumerate(s2):
            insertions = previous_row[j + 1] + 1
            deletions = current_row[j] + 1
            substitutions = previous_row[j] + (c1 != c2)
            current_row.append(min(insertions, deletions, substitutions))
        previous_row = current_row
    
    return previous_row[-1]
```

**复杂度**: O(n×m)，其中 n、m 为两个字符串长度

### 阈值计算

默认阈值 33% 的含义：
- 30 字符的锚点，允许最多 10 个字符的差异
- 容错范围：OCR 常见的单字符错误、空格差异

## Configuration / 配置

```python
DEFAULT_CONFIG = {
    "fuzzy_threshold": 0.33,     # 编辑距离阈值（相对于锚点长度）
    "case_sensitive": False,     # 大小写敏感
    "allow_overlap": False,      # 允许锚点重叠
    "min_anchor_length": 5,      # 最小锚点长度
    "max_anchor_length": 100     # 最大锚点长度
}
```

## Error Handling / 错误处理

| 场景 | 处理策略 |
|-----|---------|
| 锚点未找到 | 标记为 not_found，跳过该锚点 |
| 多个模糊匹配 | 选择编辑距离最小的位置 |
| 锚点重叠 | 根据 allow_overlap 设置合并或报错 |
| 分割后空块 | 过滤空块，记录警告 |
| 拼接不一致 | 报错，提示可能丢失内容 |

## References / 参考

- `references/levenshtein-distance.md` - Levenshtein 距离详解
- `examples/ocr-error-handling.md` - OCR 容错示例
