
# KNOWLEDGE_ENGINEERING_GRAPH - 知识工程流水线图谱

> 描述从文档到结构化知识库的完整处理流水线
> 包含文档分块、密度分析、知识提取、术语标准化、语义分桶、相似度分析、锚点分割

---

## 1. Skills 清单

| 代号 | Skill 名称 | 职责定位 | 复杂度 | 在流水线中的位置 |
|------|-----------|---------|--------|-----------------|
| kee-semantic-document-chunker | kee-semantic-document-chunker | 语义文档分块 | complex | 预处理阶段 |
| kee-semantic-density-analyzer | kee-semantic-density-analyzer | 语义密度分析 | complex | 质量评估阶段 |
| kee-mece-knowledge-extractor | kee-mece-knowledge-extractor | MECE知识提取 | complex | 核心提取阶段 |
| kee-taxonomy-normalizer | kee-taxonomy-normalizer | 术语标准化 | standard | 规范化阶段 |
| kee-semantic-bucketer | kee-semantic-bucketer | 语义分桶 | standard | 组织阶段 |
| kee-knowledge-similarity-analyzer | kee-knowledge-similarity-analyzer | 知识相似度分析 | complex | 去重/冲突检测阶段 |
| kee-anchor-based-text-splitter | kee-anchor-based-text-splitter | 锚点文本分割 | standard | 辅助分割工具 |

---

## 2. 完整知识工程流水线

```
┌──────────────────────────────────────────────────────────────────────────────┐
│                      Knowledge Engineering Pipeline                          │
│                         (文档 → 结构化知识库)                                 │
├──────────────────────────────────────────────────────────────────────────────┤
│                                                                              │
│  ┌─────────────┐                                                             │
│  │   Input     │                                                             │
│  │  原始文档    │  Markdown / PDF / Text                                      │
│  └──────┬──────┘                                                             │
│         │                                                                    │
│         ▼                                                                    │
│  ┌─────────────────────────────────────────────────────────────────────┐    │
│  │                        Phase 1: 预处理阶段                           │    │
│  │  ┌──────────┐      ┌──────────┐      ┌──────────┐                  │    │
│  │  │   kee-semantic-document-chunker    │─────►│   kee-semantic-density-analyzer    │◄────►│   kee-anchor-based-text-splitter    │                  │    │
│  │  │ 文档分块  │      │ 密度分析  │      │ 锚点分割  │                  │    │
│  │  └──────────┘      └──────────┘      └──────────┘                  │    │
│  │       │                  │                                         │    │
│  │       └──────────────────┘                                         │    │
│  │              │                                                     │    │
│  │              ▼                                                     │    │
│  │       分块 + 密度评分                                               │    │
│  └─────────────────────────────────────────────────────────────────────┘    │
│                         │                                                    │
│                         ▼                                                    │
│  ┌─────────────────────────────────────────────────────────────────────┐    │
│  │                      Phase 2: 知识提取阶段                           │    │
│  │                                                                     │    │
│  │  ┌──────────┐                                                      │    │
│  │  │   kee-mece-knowledge-extractor    │  MECE原则提取结构化知识单元(SKU)                        │    │
│  │  │ 知识提取  │  Core + Flex Schema                                   │    │
│  │  └────┬─────┘                                                      │    │
│  │       │                                                            │    │
│  │       ▼                                                            │    │
│  │   SKU列表 (带source_ref血缘追溯)                                     │    │
│  └─────────────────────────────────────────────────────────────────────┘    │
│                         │                                                    │
│                         ▼                                                    │
│  ┌─────────────────────────────────────────────────────────────────────┐    │
│  │                      Phase 3: 规范化阶段                             │    │
│  │                                                                     │    │
│  │  ┌──────────┐                                                      │    │
│  │  │    kee-taxonomy-normalizer    │  术语标准化：统一同义词、变体词                         │    │
│  │  │术语标准化 │  STRICT/FLEXIBLE 双策略                                │    │
│  │  └────┬─────┘                                                      │    │
│  │       │                                                            │    │
│  │       ▼                                                            │    │
│  │   标准化后的SKU列表                                                  │    │
│  └─────────────────────────────────────────────────────────────────────┘    │
│                         │                                                    │
│                         ▼                                                    │
│  ┌─────────────────────────────────────────────────────────────────────┐    │
│  │                      Phase 4: 组织阶段                               │    │
│  │                                                                     │    │
│  │  ┌──────────┐                                                      │    │
│  │  │    kee-semantic-bucketer    │  语义分桶：基于标签重叠度分组                           │    │
│  │  │ 语义分桶  │  Union-Find算法                                       │    │
│  │  └────┬─────┘                                                      │    │
│  │       │                                                            │    │
│  │       ▼                                                            │    │
│  │   分桶后的SKU组 (Buckets)                                            │    │
│  └─────────────────────────────────────────────────────────────────────┘    │
│                         │                                                    │
│                         ▼                                                    │
│  ┌─────────────────────────────────────────────────────────────────────┐    │
│  │                    Phase 5: 质量保障阶段                             │    │
│  │                                                                     │    │
│  │  ┌──────────┐      识别：DUPLICATE | CONFLICT | INDEPENDENT | RELATED │    │
│  │  │   kee-knowledge-similarity-analyzer    │─────────────────────────────────────────────────────   │    │
│  │  │相似度分析 │      解决：Merge(合并) | Branch(分支)                   │    │
│  │  └────┬─────┘                                                      │    │
│  │       │                                                            │    │
│  │       ▼                                                            │    │
│  │   去重/解决冲突后的SKU库                                              │    │
│  └─────────────────────────────────────────────────────────────────────┘    │
│                         │                                                    │
│                         ▼                                                    │
│  ┌─────────────┐                                                             │
│  │   Output    │                                                             │
│  │ 结构化知识库 │  可查询、可追溯、可复用                                       │
│  └─────────────┘                                                             │
│                                                                              │
└──────────────────────────────────────────────────────────────────────────────┘
```

---

## 3. 阶段详解与关联关系

### Phase 1: 预处理阶段 (Preprocessing)

#### kee-semantic-document-chunker (kee-semantic-document-chunker)

**职责**: 智能文档分块，保持语义边界

**核心功能**:
- 标题树分析 (header-tree-analyzer)
- 章节拆分 (LLM 分析分割点)
- 递归剥离超大块
- 元数据附加 (血缘追溯)

**输出**:
```python
{
    "chunks": [
        {
            "id": "chunk_0001",
            "book_index": 0,
            "title": "第一章 绪论",
            "parent_path": [],
            "content": "...",
            "start_line": 1,
            "end_line": 175,
            "tokens": 4500
        }
    ]
}
```

**下游路由**:
- → kee-semantic-density-analyzer (密度分析，决定提取策略)
- → kee-anchor-based-text-splitter (超大块分割)

---

#### kee-semantic-density-analyzer (kee-semantic-density-analyzer)

**职责**: 评估文本知识密度，识别高价值区域

**核心功能**:
- NLP 特征提取 (逻辑密度、实体密度、结构密度)
- LLM 校准 (分层采样 + 线性回归)
- 热力图可视化

**输入**: kee-semantic-document-chunker 输出的 chunks

**输出**:
```python
{
    "chunks": [
        {
            "id": "chunk_0001",
            "scores": {
                "s_logic": 0.35,
                "s_entity": 0.42,
                "s_struct": 0.28,
                "final_score": 72.5
            }
        }
    ],
    "weights": {"w_logic": 0.4, "w_entity": 0.5, "w_struct": 0.1}
}
```

**下游路由**:
- → kee-mece-knowledge-extractor (密度高的区域提取更多 SKU)

**关联强度**: ⭐⭐⭐⭐

---

#### kee-anchor-based-text-splitter (kee-anchor-based-text-splitter)

**职责**: 基于锚点的精确文本分割

**核心功能**:
- 模糊匹配定位锚点 (Levenshtein 距离)
- OCR 错误容错 (33% 阈值)
- 保持原文完整性

**输入**: 
- kee-semantic-document-chunker 的超大块 (需要进一步分割)
- 或外部提供的锚点列表

**输出**:
```python
{
    "chunks": [...],
    "anchor_results": [
        {"anchor": "第二章", "found": True, "match_type": "exact"}
    ]
}
```

**使用场景**:
- 被 kee-semantic-document-chunker 调用处理超大块
- 独立使用进行精确分割

**与 kee-semantic-document-chunker 的关系**: 被调用关系 (kee-semantic-document-chunker 内嵌 kee-anchor-based-text-splitter 逻辑)

**关联强度**: ⭐⭐⭐

---

### Phase 2: 知识提取阶段 (Extraction)

#### kee-mece-knowledge-extractor (kee-mece-knowledge-extractor)

**职责**: 从文本中提取结构化知识单元 (SKU)

**核心原则**: MECE (Mutually Exclusive, Collectively Exhaustive)

**Schema 设计**: Core + Flex 双区结构

**输入**: 
- kee-semantic-document-chunker 的 chunks
- kee-semantic-density-analyzer 的密度评分 (决定提取数量)

**输出**:
```python
{
    "skus": [
        {
            "metadata": {
                "uuid": "...",
                "name": "流动比率计算",
                "source_ref": {"chunk_id": "chunk_1", "start_line": 10}
            },
            "context": {
                "applicable_objects": ["财务分析师"],
                "prerequisites": ["资产负债表"],
                "constraints": ["仅适用于短期偿债能力评估"]
            },
            "trigger": {
                "condition_logic": "IF 需要评估短期偿债能力 THEN 计算流动比率"
            },
            "core_logic": {
                "logic_type": "Formula",
                "execution_body": "流动比率 = 流动资产 / 流动负债...",
                "variables": [...]
            },
            "output": {
                "output_type": "Value",
                "result_template": "流动比率为 {value}，{interpretation}"
            },
            "custom_attributes": {
                "domain_tags": ["财务分析", "比率计算"],
                "importance": "high"
            }
        }
    ]
}
```

**下游路由**:
- → kee-taxonomy-normalizer (术语标准化)

**关联强度**: ⭐⭐⭐⭐⭐ (核心节点)

---

### Phase 3: 规范化阶段 (Normalization)

#### kee-taxonomy-normalizer (kee-taxonomy-normalizer)

**职责**: 统一多来源数据中的术语表达

**双策略模式**:
- **STRICT**: applicable_objects (仅合并 100% 相同)
- **FLEXIBLE**: domain_tags (合并同义词、变体)

**输入**: kee-mece-knowledge-extractor 的 SKU 列表

**输出**:
```python
{
    "mappings": {
        "applicable_objects": {
            "财务报表": "财务报表",
            "Financial Statements": "财务报表"
        },
        "domain_tags": {
            "财务分析": "财务分析",
            "financial analysis": "财务分析",
            "Financial Analysis": "财务分析"
        }
    },
    "normalized_skus": [...]
}
```

**下游路由**:
- → kee-semantic-bucketer (语义分桶)

**关联强度**: ⭐⭐⭐⭐

---

### Phase 4: 组织阶段 (Organization)

#### kee-semantic-bucketer (kee-semantic-bucketer)

**职责**: 基于标签重叠度将 SKU 分组

**核心算法**: Union-Find (并查集)

**输入**: kee-taxonomy-normalizer 标准化后的 SKU 列表

**输出**:
```python
{
    "buckets": [
        {
            "bucket_id": "bucket_0",
            "sku_uuids": ["uuid1", "uuid2", "uuid3"],
            "size": 3,
            "shared_features": ["财务分析"],
            "cohesion": 0.75
        }
    ]
}
```

**下游路由**:
- → kee-knowledge-similarity-analyzer (桶内相似度分析)

**关联强度**: ⭐⭐⭐⭐

---

### Phase 5: 质量保障阶段 (Quality Assurance)

#### kee-knowledge-similarity-analyzer (kee-knowledge-similarity-analyzer)

**职责**: 多维度相似度分析，识别重复/冲突

**三维评估框架**:
- **S_anchor**: 场景相似度
- **S_logic**: 执行逻辑相似度
- **S_outcome**: 输出相似度

**关系分类**:
- **DUPLICATE**: 高场景 + 高逻辑 + 高输出 → 合并
- **CONFLICT**: 高场景 + 低输出 → 分支
- **INDEPENDENT**: 低场景 → 无关
- **RELATED**: 其他 → 相关但可共存

**输入**: kee-semantic-bucketer 的分桶结果 (在桶内比较)

**输出**:
```python
{
    "similarities": [
        {
            "pair": ["uuid1", "uuid2"],
            "s_anchor": 0.85,
            "s_logic": 0.90,
            "s_outcome": 0.88,
            "relationship": "DUPLICATE"
        }
    ],
    "grouped": {
        "duplicates": [["uuid1", "uuid2"]],
        "conflicts": [...],
        "resolved": [...]
    }
}
```

**冲突解决**:
- **Merge**: 合并重复 SKU
- **Branch**: 为冲突创建分支逻辑

**输出终点**: 最终结构化知识库

**关联强度**: ⭐⭐⭐⭐⭐ (质量守门员)

---

## 4. 数据流向图

```
Raw Document (Markdown/PDF/Text)
    │
    ▼
┌─────────────────────────────────────────┐
│ kee-semantic-document-chunker: kee-semantic-document-chunker          │
│ Output: Chunks with metadata            │
└────────────┬────────────────────────────┘
             │
    ┌────────┴────────┐
    ▼                 ▼
┌─────────────────┐ ┌─────────────────┐
│ kee-semantic-density-analyzer: 密度分析    │ │ kee-anchor-based-text-splitter: 锚点分割    │
│ (评估价值)       │ │ (超大块细分)     │
└────────┬────────┘ └─────────────────┘
         │
         ▼
┌─────────────────────────────────────────┐
│ kee-mece-knowledge-extractor: kee-mece-knowledge-extractor           │
│ Input: Chunks + Density Scores          │
│ Output: SKU List (Core + Flex Schema)   │
└────────────┬────────────────────────────┘
             │
             ▼
┌─────────────────────────────────────────┐
│ kee-taxonomy-normalizer: kee-taxonomy-normalizer                 │
│ Input: SKU List                         │
│ Output: Normalized SKUs                 │
│ Strategy: STRICT (objects) / FLEXIBLE (tags)
└────────────┬────────────────────────────┘
             │
             ▼
┌─────────────────────────────────────────┐
│ kee-semantic-bucketer: kee-semantic-bucketer                   │
│ Input: Normalized SKUs                  │
│ Output: Buckets (Union-Find)            │
└────────────┬────────────────────────────┘
             │
             ▼
┌─────────────────────────────────────────┐
│ kee-knowledge-similarity-analyzer: kee-knowledge-similarity-analyzer      │
│ Input: Buckets                          │
│ Output: Similarity Matrix + Resolution  │
│ Resolution: Merge | Branch | Keep       │
└────────────┬────────────────────────────┘
             │
             ▼
┌─────────────────────────────────────────┐
│ Final Output: Structured Knowledge Base │
│ Features: Queryable, Traceable, Reusable│
└─────────────────────────────────────────┘
```

---

## 5. 关联矩阵

### 5.1 上游依赖矩阵

| Skill | 直接上游 | 间接上游 | 依赖类型 |
|-------|---------|---------|----------|
| kee-semantic-density-analyzer | kee-semantic-document-chunker | - | 数据依赖 |
| kee-anchor-based-text-splitter | kee-semantic-document-chunker | - | 调用依赖 |
| kee-mece-knowledge-extractor | kee-semantic-document-chunker, kee-semantic-density-analyzer | - | 数据依赖 |
| kee-taxonomy-normalizer | kee-mece-knowledge-extractor | kee-semantic-document-chunker, kee-semantic-density-analyzer | 数据依赖 |
| kee-semantic-bucketer | kee-taxonomy-normalizer | kee-mece-knowledge-extractor, kee-semantic-density-analyzer, kee-semantic-document-chunker | 数据依赖 |
| kee-knowledge-similarity-analyzer | kee-semantic-bucketer | kee-taxonomy-normalizer, kee-mece-knowledge-extractor, kee-semantic-density-analyzer, kee-semantic-document-chunker | 数据依赖 |

### 5.2 下游路由矩阵

| Skill | 直接下游 | 间接下游 | 输出类型 |
|-------|---------|---------|----------|
| kee-semantic-document-chunker | kee-semantic-density-analyzer, kee-mece-knowledge-extractor | kee-taxonomy-normalizer, kee-semantic-bucketer, kee-knowledge-similarity-analyzer | Chunks |
| kee-semantic-density-analyzer | kee-mece-knowledge-extractor | kee-taxonomy-normalizer, kee-semantic-bucketer, kee-knowledge-similarity-analyzer | Density Scores |
| kee-mece-knowledge-extractor | kee-taxonomy-normalizer | kee-semantic-bucketer, kee-knowledge-similarity-analyzer | SKUs |
| kee-taxonomy-normalizer | kee-semantic-bucketer | kee-knowledge-similarity-analyzer | Normalized SKUs |
| kee-semantic-bucketer | kee-knowledge-similarity-analyzer | - | Buckets |
| kee-knowledge-similarity-analyzer | - | - | Final KB |

---

## 6. 业务链路模式

### 6.1 完整流水线 (Full Pipeline)

```
kee-semantic-document-chunker → kee-semantic-density-analyzer → kee-mece-knowledge-extractor → kee-taxonomy-normalizer → kee-semantic-bucketer → kee-knowledge-similarity-analyzer
```

**适用场景**: 从原始文档构建全新知识库

**执行时间**: 长 (涉及所有阶段)

**输出质量**: 最高 (经过完整处理)

---

### 6.2 快速提取 (Quick Extraction)

```
kee-semantic-document-chunker → kee-mece-knowledge-extractor
```

**适用场景**: 
- 文档质量已知较高
- 术语已统一
- 快速原型验证

**执行时间**: 短

**输出质量**: 中等 (缺少标准化和质量保障)

---

### 6.3 知识库维护 (KB Maintenance)

```
kee-mece-knowledge-extractor (新文档) → kee-taxonomy-normalizer → kee-semantic-bucketer → kee-knowledge-similarity-analyzer (与现有库合并)
```

**适用场景**: 
- 向现有知识库添加新内容
- 定期质量检查

---

### 6.4 质量审计 (Quality Audit)

```
kee-semantic-bucketer → kee-knowledge-similarity-analyzer
```

**适用场景**: 
- 对现有知识库进行去重和冲突检测
- 不重新提取，仅做质量保障

---

## 7. 与 LUTE Core Skills 的集成

```
Knowledge Engineering Pipeline          LUTE Core Skills
        │                                       │
        ▼                                       ▼
┌─────────────────┐                   ┌─────────────────┐
│  kee-knowledge-similarity-analyzer Output     │                   │   LSC Input     │
│  (结构化知识)    │──────────────────►│  (创建 Skill)   │
│                 │   高价值知识单元     │                 │
└─────────────────┘                   └────────┬────────┘
                                               │
                                               ▼
                                      ┌─────────────────┐
                                      │   LSE + LSO     │
                                      │ (评估优化循环)   │
                                      └────────┬────────┘
                                               │
                                               ▼
                                      ┌─────────────────┐
                                      │  发布为 Skill    │
                                      │  (可复用知识)    │
                                      └─────────────────┘
```

**集成点**:
- kee-knowledge-similarity-analyzer 输出的高质量 SKU 可作为 LSC 的输入
- 将领域知识封装为可复用的 Skills

---

## 8. 配置建议

### 8.1 中文文档配置

```python
{
    "language": "zh",
    "chars_per_token": 2.0,
    "levenshtein_threshold": 0.33,
    "mece_target_count": "1 SKU / 1500 tokens",
    "taxonomy_mode": {"objects": "STRICT", "tags": "FLEXIBLE"},
    "bucket_threshold": 0.5,
    "similarity_thresholds": {"high": 0.7, "low": 0.3}
}
```

### 8.2 英文文档配置

```python
{
    "language": "en",
    "chars_per_token": 4.0,
    "levenshtein_threshold": 0.33,
    "mece_target_count": "1 SKU / 800 tokens",
    ...
}
```

---

## 9. 性能指标

| 阶段 | 处理速度 | 瓶颈 |
|------|---------|------|
| kee-semantic-document-chunker | ~1MB/s | LLM 分割点分析 |
| kee-semantic-density-analyzer | ~100 chunks/s | LLM 校准采样 |
| kee-mece-knowledge-extractor | ~1 chunk/3s | LLM 提取调用 |
| kee-taxonomy-normalizer | ~100 SKUs/s | LLM 标准化 |
| kee-semantic-bucketer | ~1000 SKUs/s | Union-Find 计算 |
| kee-knowledge-similarity-analyzer | ~50 pairs/s | 嵌入向量计算 |

**优化建议**: 
- kee-mece-knowledge-extractor 和 kee-taxonomy-normalizer 阶段使用批处理
- kee-knowledge-similarity-analyzer 阶段限制在桶内比较

---

## 10. 完成标准 (Definition of Done)

| 检查项 | 工具 | 标准 |
|--------|------|------|
| 分块边界正确 | kee-semantic-document-chunker | 章节完整性 > 95% |
| 密度评分合理 | kee-semantic-density-analyzer | R² > 0.7 |
| SKU 完整提取 | kee-mece-knowledge-extractor | Core 字段完整率 > 95% |
| 术语统一 | kee-taxonomy-normalizer | 缩减率 20-50% |
| 分桶合理 | kee-semantic-bucketer | 最大桶 < 32 SKUs |
| 去重彻底 | kee-knowledge-similarity-analyzer | 重复检测准确率 > 90% |
| 无冲突 | kee-knowledge-similarity-analyzer | 冲突解决率 100% |

---

**图谱版本**: 1.0.0  
**创建日期**: 2026-04-03  
**Skills 数量**: 7  
**流水线阶段**: 5  
**核心节点**: kee-mece-knowledge-extractor (知识提取), kee-knowledge-similarity-analyzer (质量保障)
