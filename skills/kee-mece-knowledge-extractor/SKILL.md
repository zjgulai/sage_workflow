---
name: kee-mece-knowledge-extractor
description: |
  MECE 原则知识提取器，从文本中提取结构化知识单元（SKU）。
  遵循互斥且完备（Mutually Exclusive, Collectively Exhaustive）原则，
  确保知识单元不重叠、不遗漏。当用户需要从文档提取结构化知识、
  构建知识库、准备 RAG 训练数据时使用。
  触发词：MECE提取、知识提取、SKU提取、结构化知识、知识单元。
when_not_to_use: |
  不用于比较知识单元相似性、判重去重、冲突一致性检查或建立知识关联。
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
    limitations: ["Schema 严格性需额外验证"]
  minimax:
    status: "bridge"
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    response_text:
      type: string
      minLength: 1
  required:
  - response_text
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

# MECE Knowledge Extractor - MECE 知识提取器

从文本中提取结构化知识单元（SKU），遵循 MECE 原则（互斥且完备）。支持 Core + Flex 双区 Schema，既保证结构一致性，又允许领域特定扩展。

## When to Use / 何时使用

- 从专业书籍/论文提取结构化知识
- 构建可复用的知识单元库
- 为 AI Agent 准备知识基础
- 将非结构化文档转为结构化数据
- 需要保持知识血缘追溯（来源、位置）
- 后续需要进行知识融合与去重

## When Not to Use / 何时不该使用

- 只需要简单关键词提取
- 文档是非知识性内容（小说、散文）
- 不需要结构化输出的场景
- 实时性要求极高（LLM 调用有延迟）

## Core Workflow / 核心流程

### Step 1: 目标数量计算（内嵌 density-aware-extractor）

基于文本密度决定提取数量：

```python
def estimate_target_count(chunk: dict, density_data: dict = None) -> int:
    token_count = chunk.get('tokens', len(chunk['content']) // 2)
    
    # 基础估算: 1 SKU / 1500 tokens
    base_count = max(1, token_count // 1500)
    
    if density_data:
        # 根据密度评分调整
        score = chunk.get('density_score', 20)
        mean = density_data.get('mean_score', 20)
        scale = score / mean if mean > 0 else 1.0
        adjusted = int(base_count * scale * 1.2)  # 1.2 冗余因子
        return max(1, adjusted)
    
    return base_count
```

### Step 2: LLM 知识提取

**Prompt 设计要点**:

```markdown
## 任务
分析以下文本，提取 ALL distinct knowledge units，遵循 MECE 原则。

## MECE 原则
- **Mutually Exclusive**: 每个 SKU 代表 ONE 独立概念/规则/流程
- **Collectively Exhaustive**: 一起覆盖文本全部内容，无遗漏

## 目标数量
基于密度分析，约 {target_count} 个知识单元（根据实际内容调整）

## SKU Schema

### Core Area（必含）
```json
{
  "metadata": {
    "name": "知识单元名称",
    "snippet": "原文关键句（最多100字符）"
  },
  "context": {
    "applicable_objects": ["适用对象列表"],
    "prerequisites": ["前置条件/数据依赖"],
    "constraints": ["约束条件/不适用场景"]
  },
  "trigger": {
    "condition_logic": "触发条件逻辑（IF...THEN...）"
  },
  "core_logic": {
    "logic_type": "Formula|Decision_Tree|Heuristic|Process",
    "execution_body": "详细执行逻辑（最重要字段，必须全面）",
    "variables": [{"name": "", "type": "", "description": ""}]
  },
  "output": {
    "output_type": "Value|Alert|Action",
    "result_template": "结果解释模板"
  }
}
```

### Flex Area（LLM 自定义）
```json
{
  "custom_attributes": {
    "domain_tags": ["领域标签"],
    "importance": "high|medium|low",
    "...": "其他相关字段"
  },
  "schema_explanation": "解释自定义字段的用途"
}
```

## CRITICAL: execution_body 要求
必须 COMPREHENSIVE，包含：
1. 所有细节（数字、阈值、公式、示例）
2. 推理过程（如果原文解释）
3. 结构化格式（编号步骤、项目符号）
4. 边界情况（例外、特殊情况）

好示例：包含完整步骤、阈值、公式
坏示例：简单摘要、省略细节

## 源文本
[文本内容]

输出 ONLY JSON array，无其他文本。
```

### Step 3: 结果解析（内嵌 structured-knowledge-parser）

```python
def parse_sku_response(response: str, chunk_info: dict) -> list[SKU]:
    # 1. 清理响应（去除 markdown 代码块）
    response = clean_json_response(response)
    
    # 2. JSON 解析
    sku_list = json.loads(response)
    
    # 3. 构建 SKU 对象
    skus = []
    for i, data in enumerate(sku_list):
        sku = SKU(
            metadata=SKUMetadata(
                uuid=str(uuid.uuid4()),
                name=data['metadata']['name'],
                source_ref={
                    'chunk_id': chunk_info['id'],
                    'book_index': chunk_info.get('book_index', 0),
                    'start_line': chunk_info.get('start_line', 0),
                    'end_line': chunk_info.get('end_line', 0),
                    'snippet': data['metadata']['snippet']
                }
            ),
            context=SKUContext(**data['context']),
            trigger=SKUTrigger(**data['trigger']),
            core_logic=SKUCoreLogic(**data['core_logic']),
            output=SKUOutput(**data['output']),
            custom_attributes=data.get('custom_attributes', {}),
            schema_explanation=data.get('schema_explanation', '')
        )
        skus.append(sku)
    
    return skus
```

### Step 4: Schema 验证

```python
def validate_sku(sku: SKU) -> tuple[bool, list[str]]:
    errors = []
    
    # Core 字段检查
    if not sku.metadata.name:
        errors.append("metadata.name 为空")
    
    if not sku.core_logic.execution_body:
        errors.append("core_logic.execution_body 为空")
    elif len(sku.core_logic.execution_body) < 50:
        errors.append("execution_body 过短，可能缺少细节")
    
    if not sku.trigger.condition_logic:
        errors.append("trigger.condition_logic 为空")
    
    # 类型检查
    if sku.core_logic.logic_type not in ['Formula', 'Decision_Tree', 'Heuristic', 'Process']:
        errors.append(f"未知的 logic_type: {sku.core_logic.logic_type}")
    
    return len(errors) == 0, errors
```

## Input / 输入

```python
{
    "chunks": [                  # 文本块列表
        {
            "id": str,
            "content": str,
            "book_index": int,   # 在原文中的顺序
            "start_line": int,
            "end_line": int,
            "density_score": float  # 可选：密度评分
        }
    ],
    "config": {
        "language": str,         # "zh" | "en"
        "output_language": str,  # 输出语言
        "rate_limit": float,     # API 调用间隔（秒）
        "validate_schema": bool  # 是否验证 Schema
    }
}
```

## Configuration / 配置

```python
DEFAULT_CONFIG = {
    "language": "zh",
    "output_language": "English",
    "rate_limit": 3.0,           # 秒
    "validate_schema": True,
    "min_execution_body_length": 50,
    "max_skus_per_chunk": 20     # 防止过度提取
}
```

## Embedded Components / 内嵌组件

### density-aware-extractor
- 基于 token 数计算基础目标数
- 根据密度评分调整
- 动态决定每块提取数量

### structured-knowledge-parser
- JSON 响应清理（去除 markdown）
- UUID 生成
- Source ref 构建
- Schema 映射

## Design Patterns / 设计模式

### Pattern 1: Core + Flex Schema
- Core: 固定结构，保证一致性
- Flex: 允许扩展，适应不同领域

### Pattern 2: MECE 分解
- 互斥：每个 SKU 独立完整
- 完备：一起覆盖全部内容

### Pattern 3: Source Traceability
- 每个 SKU 记录来源位置
- 支持血缘追溯

## Error Handling / 错误处理

| 场景 | 处理 |
|-----|------|
| LLM 返回无效 JSON | 重试 1 次，失败则跳过该块 |
| Schema 验证失败 | 记录错误，保留部分有效 SKU |
| extraction_body 过短 | 标记警告，要求 LLM 补充 |
| 提取数量过多 | 截断至 max_skus_per_chunk |

## References / 参考

- `references/sku-schema.md` - SKU Schema 完整规范
- `references/mece-principles.md` - MECE 原则详解
- `references/prompt-engineering.md` - Prompt 设计最佳实践
