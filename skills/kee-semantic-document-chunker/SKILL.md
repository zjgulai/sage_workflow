---
name: kee-semantic-document-chunker
description: |
  智能文档分块，保持语义边界，生成层次化的文本块结构。
  当用户需要对长文档进行语义感知的分块、处理 Markdown 文档、
  保持章节和段落完整性、构建 RAG 知识库时使用。
  触发词：文档分块、语义分块、智能分块、markdown分块、章节拆分、文本分块。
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
    limitations: ["需要显式提供层级结构"]
  minimax:
    status: "bridge"
    limitations: ["中文优化版本"]
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    headers:
      type: array
      items:
        type: object
  required:
  - headers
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

# Semantic Document Chunker - 语义文档分块器

智能分析文档结构，基于标题层级和语义边界将长文档分割为保持完整性的文本块。支持两阶段分块策略：先按章节粗分，再递归细分超大块。

## When to Use / 何时使用

- 处理长文档（> 10,000 tokens）需要分割为可处理的块
- 构建 RAG 知识库，需要保持语义边界
- 分析 Markdown 格式的书籍、论文、技术文档
- 需要维护文档的层级结构（父子关系）
- 提取文档大纲和章节结构
- 为后续知识提取准备结构化输入

## When Not to Use / 何时不该使用

- 文档已经很短（< 1,000 tokens），无需分块
- 不需要保持语义边界的简单切分（使用固定长度切分即可）
- 处理非结构化纯文本（无标题层级）
- 实时流式处理场景（本 Skill 需要完整文档）
- 需要细粒度句子级分割（本 Skill 以段落/章节为单位）

## Core Workflow / 核心流程

### Phase 1: 标题树分析（内嵌 header-tree-analyzer）

**目标**: 提取文档的标题层级结构

**步骤**:
1. 使用正则表达式匹配所有 Markdown 标题：`^(#{1,6})\s+(.+)$`
2. 记录标题级别（1-6）和行号
3. 构建标题树结构，识别父子关系
4. 生成标题树文本表示供 LLM 分析

**输出**:
```python
headers = [
    {"level": 1, "text": "第一章", "line_number": 1},
    {"level": 2, "text": "1.1 节", "line_number": 25},
    ...
]
```

### Phase 2: 章节拆分

**目标**: 使用 LLM 决定逻辑分割点

**步骤**:
1. 计算文档统计信息：字符数、预估 tokens、标题数量
2. 构建 Prompt 请求 LLM 分析分割点

**LLM Prompt 模板**:
```
分析文档结构，识别 SPLIT POINTS
规则：
- 每个 chunk < 100,000 tokens
- 在逻辑边界分割（章节之间）
- 优先在高层级标题处分割
- 保持相关内容的完整性

输出格式：
{"split_points": [175, 788, 2836], "reasoning": "分割理由"}
```

3. 解析 LLM 响应，获取分割行号
4. 处理边界情况：
   - LLM 返回无效 JSON → 使用默认分割（章节标题处）
   - 分割点过少 → 添加更多分割点确保块大小
   - 分割点过多 → 合并相邻小分割

**输出**: ChunkNode 列表（初始块）

### Phase 3: 递归剥离（需要 anchor-based-text-splitter）

**目标**: 将超大块递归分割为合适大小

**步骤**:
1. 遍历所有初始块
2. 对每个块检查大小：`estimated_tokens = len(content) // CHARS_PER_TOKEN`
3. 如果 `estimated_tokens > CHUNK_MAX_TOKENS`，调用 anchor-based-text-splitter
4. 对每个子块递归检查，直到所有块都小于阈值或达到最大迭代次数

**配置参数**:
- `CHUNK_MAX_TOKENS`: 最大 tokens 阈值（默认 8000）
- `CHUNK_MAX_ITERATIONS`: 最大递归深度（默认 3）
- `CHARS_PER_TOKEN`: 字符/token 比例（中文 2，英文 4）

### Phase 4: 元数据附加

**目标**: 为每个块附加完整的追踪信息

**附加字段**:
```yaml
---
id: chunk_0001
book_index: 0              # 在原文中的顺序
title: "第一章 绪论"        # 块标题
parent_path: []            # 父级路径层级
start_line: 1              # 起始行号
end_line: 175              # 结束行号
iteration: 1               # 分块迭代次数
tokens: ~4500              # 预估 tokens
---
```

## Input / 输入

```python
{
    "content": str,                    # Markdown 格式文档内容
    "config": {
        "max_tokens": int,             # 默认 8000
        "max_iterations": int,         # 默认 3
        "chars_per_token": float,      # 默认 2.0 (中文)
        "language": str                # "zh" | "en"
    }
}
```

## Output / 输出

```python
{
    "chunks": [
        {
            "id": str,                 # chunk_0001
            "book_index": int,         # 0, 1, 2, ...
            "title": str,              # 块标题
            "parent_path": list[str],  # ["父标题", "祖父标题"]
            "content": str,            # 块内容
            "start_line": int,         # 起始行
            "end_line": int,           # 结束行
            "iteration": int,          # 分块迭代次数
            "tokens": int              # 预估 tokens
        }
    ],
    "tree": {                          # 层级树结构
        "id": "root",
        "title": str,
        "children": [...]
    }
}
```

## Embedded Components / 内嵌组件

本 Skill 内嵌以下功能，不依赖外部 Skills：

### header-tree-analyzer（标题树分析器）

**功能**: 提取 Markdown 文档的标题层级结构

**输入**: Markdown 文本
**输出**: 标题列表（含级别、行号）

**实现要点**:
- 正则匹配：`r'^(#{1,6})\s+(.+)$'`
- 支持 1-6 级标题
- 记录每行号便于定位

## Design Patterns / 设计模式

### Pattern 1: Progressive Disclosure（渐进式披露）

文档结构按层级披露：
1. Metadata（YAML frontmatter）- 快速识别
2. When to Use - 判断是否适用
3. Core Workflow - 详细执行步骤
4. References - 深入技术细节

### Pattern 2: Two-Phase Chunking（两阶段分块）

先粗分（章节）后细分（锚点）：
- 第一阶段使用 LLM 分析整体结构（便宜、快速）
- 第二阶段仅在需要时处理超大块（精确、可控）

### Pattern 3: Anchor-Based Splitting（锚点分割）

不直接输出新块内容，而是输出锚点标记：
- 可验证：锚点必须在原文中存在
- 可追溯：知道分割位置的确切原文
- 容错性：模糊匹配处理 OCR 错误

## Error Handling / 错误处理

| 错误场景 | 处理策略 |
|---------|---------|
| LLM 返回无效 JSON | 使用默认分割（章节标题） |
| 分割点落在段落中间 | 调整至最近段落边界 |
| 块仍然过大（> max_tokens） | 强制二分切分 |
| 标题层级跳跃（# 后直接 ###） | 自动填充虚拟层级 |

## Configuration / 配置

```python
DEFAULT_CONFIG = {
    "max_tokens": 8000,           # 最大 tokens 阈值
    "max_iterations": 3,          # 最大递归深度
    "anchor_length": 30,          # 锚点长度（字符）
    "chars_per_token": 2.0,       # 中文 2，英文 4
    "levenshtein_threshold": 0.33 # 模糊匹配容错率
}
```

## Usage Example / 使用示例

```python
from semantic_document_chunker import DocumentChunker

# 初始化
chunker = DocumentChunker(
    content=markdown_text,
    config={"max_tokens": 8000, "language": "zh"}
)

# 执行分块
result = chunker.chunk()

# 访问结果
for chunk in result["chunks"]:
    print(f"{chunk['id']}: {chunk['title']} (~{chunk['tokens']} tokens)")
```

## Resources / 参考资源

### References
- `references/anchor-splitting.md` - 锚点分割模式详解
- `references/header-patterns.md` - 标题结构识别模式
- `references/llm-prompts.md` - LLM Prompt 模板

### Examples
- `examples/book-chunking.md` - 书籍分块示例
- `examples/paper-chunking.md` - 论文分块示例

## Definition of Done / 完成标准

- [ ] 正确识别 1-6 级 Markdown 标题
- [ ] LLM 分割点分析准确率 > 90%
- [ ] 生成的块大小均匀（标准差 < 20%）
- [ ] 保持所有原文内容无遗漏
- [ ] 层级关系正确（parent_path 准确）
- [ ] 支持中英文文档
- [ ] 通过 Iron Law Testing

## Methodology Audit / 方法论审计

### Skill Type
**Technique** - 有明确步骤的技术方法

本 Skill 提供一套智能文档分块技术，解决长文档处理中的语义边界保持问题。

### Competitive Moat / 竞争壁垒

| 壁垒类型 | 具体体现 |
|---------|---------|
| **行业洞察** | 从 pdf2skills 项目中提炼：简单固定长度切分会破坏语义边界，纯 LLM 分割会产生幻觉；两阶段分块（章节拆分 + 锚点细分）是最佳平衡 |
| **失败案例** | 常见错误：单阶段 LLM 分割在处理超大文档时超出上下文限制；两阶段模式先粗分（标题结构）后细分（锚点定位），避免此问题 |
| **反共识框架** | 行业常用固定长度切分或纯 LLM 分割，本 Skill 提出"LLM 分析结构 + 锚点精确分割"的混合模式 |

### Homogenization Check / 同质化检测

- ❌ 非教科书式流程（虽有文本分割概念，但与 LLM 结合的两阶段模式是创新）
- ❌ 非通用 AI 步骤（需要理解锚点模式和模糊匹配）
- ✅ 包含判断逻辑（分块大小控制、递归深度限制）
- ✅ 有行业语境（从知识工程实践提炼）

**渐进式披露层级**:
1. Metadata: 快速识别功能
2. When to Use: 判断适用性
3. Core Workflow: 4 个明确阶段
4. References: 深入实现细节
