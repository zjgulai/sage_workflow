---
name: voc-nlp-enrichment
description: 'VOC (Voice of Customer) 数据 NLP 增量处理工作流。

  当用户提及"VOC数据处理"、"客户声音分析"、"NLP文本处理"、

  "客户反馈分析"、"情感分析"、"文本挖掘"时使用。


  适用场景：电商评论分析、客服对话分析、社交媒体舆情、用户反馈挖掘。

  不适用场景：结构化数据分析、图像处理、实时流处理。

  '
version: 1.0.0
complexity: complex
compatibility:
  Codex:
    status: native
  kimi:
    status: native
  cursor:
    status: native
  gpt:
    status: bridge
  minimax:
    status: bridge
when_not_to_use:
- 超出本技能声明职责边界的无关通用闲聊或缺少必要输入上下文的请求
---

# VOC 数据 NLP 增量处理工作流

执行 VOC (Voice of Customer) 数据的 NLP 增量处理，包括文本清洗、情感分析、主题提取、趋势分析等。

## 核心工作流

### 阶段一：数据准备与清洗

1. **数据接入**
   - 支持格式：CSV、JSON、数据库直连
   - 增量识别：基于时间戳或ID识别新增数据

2. **文本清洗**
   - 去除噪声（HTML标签、特殊字符）
   - 标准化处理（大小写、繁简转换）
   - 分词与词性标注

### 阶段二：NLP 分析

1. **情感分析**
   - 极性判断（正面/负面/中性）
   - 情感强度评分
   - 方面级情感分析

2. **主题提取**
   - 关键词提取（TF-IDF、TextRank）
   - 主题聚类（LDA、K-Means）
   - 实体识别（产品、品牌、人物）

3. **趋势分析**
   - 时间序列情感变化
   - 热点话题演化
   - 异常检测

### 阶段三：输出与可视化

1. **结构化输出**
   - 分析结果表格
   - 关键洞察摘要
   - 行动建议

2. **可视化报告**
   - 情感分布图表
   - 词云展示
   - 趋势折线图

## 资源引用

| 资源 | 用途 |
|------|------|
| `references/workflow-detail.md` | 详细处理流程 |
| `scripts/preprocess.py` | 数据预处理脚本 |

## 输入

- 业务目标描述与相关结构化数据上下文。


## 输出

- 结构化分析结果、边界说明与可执行行动建议。
