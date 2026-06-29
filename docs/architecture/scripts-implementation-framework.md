---
title: Skill Scripts 实施框架
doc_type: architecture
module: lute-skills-scripts
topic: scripts-implementation
status: draft
created: 2026-06-28
source: ai
---

# Skill Scripts 实施框架

> 81 个 Skill 中仅 2 个 (2.5%) 有可执行脚本。本文档定义全量补齐策略。

## 审计总览

| 脚本需求类型 | 数量 | 说明 |
|-------------|------|------|
| DETERMINISTIC | 15 | 纯算法，无需 LLM，可直接写 Python |
| DATA_PROCESSING | 18 | 数据变换管线，核心确定性 + 可选 LLM |
| HYBRID | 7 | 确定性计算 + LLM 校准/判断 |
| LLM_PIPELINE | 37 | 核心为 LLM 推理，需统一 prompt 管线封装 |
| FORMAT_CONVERSION | 4 | 结构化数据生成/转换 |

**已实现**: file-history-manager (3 scripts), lute-skills-creator (2 scripts)

## 实施梯队

### Tier 0: 共享基础设施 (先做)

```
skills/_shared/
├── __init__.py
├── ecom_kpi.py        # 电商 KPI 共享计算 (GMV/AOV/转化率/复购率/留存)
├── llm_pipeline.py    # 统一 LLM Pipeline 封装 (prompt模板化 + API调用 + 重试)
├── data_validator.py  # 共享数据校验 (CSV格式检测/字段映射/异常检测)
└── graph_algo.py      # 图谱算法 (Levenshtein/Union-Find/Jaccard/余弦相似度)
```

### Tier 1: 数据入口 Skill (最高频入口)

| Skill | 类型 | 脚本数 | 依赖 |
|-------|------|--------|------|
| ecom-csv-processor | DETERMINISTIC | 6 | _shared |
| kee-anchor-based-text-splitter | DETERMINISTIC | 4 | _shared |
| kee-semantic-bucketer | DETERMINISTIC | 3 | _shared |
| cross-border-product-selection | DATA_PROCESSING | 5 | _shared |

### Tier 2: 分析链 (ecom 系列 + da 系列)

| Skill | 类型 | 脚本数 | 依赖 |
|-------|------|--------|------|
| ecom-daily-report | DETERMINISTIC | 5 | _shared/ecom_kpi |
| ecom-monthly-review | DETERMINISTIC | 4 | _shared/ecom_kpi |
| ecom-quarterly-strategy | DETERMINISTIC | 4 | _shared/ecom_kpi |
| ecom-promo-analysis | DETERMINISTIC | 5 | _shared/ecom_kpi |
| da-ecom-insights | DATA_PROCESSING | 4 | _shared/ecom_kpi |
| da-voc-sentiment-analyzer | DATA_PROCESSING | 4 | _shared/data_validator |

### Tier 3: 供应链 + 销售运营

| Skill | 类型 | 脚本数 |
|-------|------|--------|
| scm-inventory-forecaster | DATA_PROCESSING | 4 |
| scm-logistics-optimizer | DATA_PROCESSING | 3 |
| scm-supplier-evaluator | DATA_PROCESSING | 2 |
| so-amazon-ppc-analyzer | DATA_PROCESSING | 3 |
| pp-product-research-matrix | DATA_PROCESSING | 2 |
| pp-jtbd-analyzer | DATA_PROCESSING | 2 |

### Tier 4: CBEC 专项 + SEO + 知识工程

| Skill | 类型 | 脚本数 |
|-------|------|--------|
| cbec-product-attribute-analyzer | DATA_PROCESSING | 5 |
| cbec-category-sourcing-report | DATA_PROCESSING | 4 |
| cbec-customer-voice-analyzer | DATA_PROCESSING | 4 |
| cbec-trend-timing-analyzer | DATA_PROCESSING | 3 |
| cbec-tech-pack-generator | DATA_PROCESSING | 3 |
| cbec-intelligence-radar | DATA_PROCESSING | 4 |
| cbec-product-data-analyzer | DATA_PROCESSING | 3 |
| seo-competitor-analyzer | DATA_PROCESSING | 3 |
| seo-content-optimizer | DATA_PROCESSING | 3 |
| seo-technical-audit | DATA_PROCESSING | 4 |
| seo-geo-optimizer | FORMAT_CONVERSION | 3 |
| seo-multilingual | FORMAT_CONVERSION | 3 |
| so-amazon-listing-optimizer | FORMAT_CONVERSION | 3 |
| so-multi-platform-listing-generator | FORMAT_CONVERSION | 1 |
| kee-semantic-density-analyzer | HYBRID | 6 |
| kee-semantic-document-chunker | HYBRID | 5 |
| kee-mece-knowledge-extractor | LLM_PIPELINE | 4 |
| kee-knowledge-similarity-analyzer | LLM_PIPELINE | 6 |
| kee-taxonomy-normalizer | LLM_PIPELINE | 3 |

### Tier 5: LLM Pipeline 统一封装 (剩余 37 个)

所有 LLM_PIPELINE 类 Skill 共用 `_shared/llm_pipeline.py`，每个 Skill 只需一个 `scripts/run.py` 入口 + prompt 模板。

## 脚本接口规范

每个 Skill 的 scripts 目录结构：

```
skills/{skill-name}/scripts/
├── __init__.py
├── run.py              # 主入口，CLI 参数解析
├── core.py             # 核心算法逻辑
└── {辅助模块}.py       # 按需
```

### run.py 统一接口

```python
"""用法: python run.py --input <file.json> --output <file.json>"""

import argparse, json
from .core import process

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--input', required=True)
    parser.add_argument('--output', default='-')  # stdout
    parser.add_argument('--config', default=None)
    args = parser.parse_args()
    
    with open(args.input) as f:
        data = json.load(f)
    
    result = process(data)
    
    if args.output == '-':
        print(json.dumps(result, indent=2, ensure_ascii=False))
    else:
        with open(args.output, 'w') as f:
            json.dump(result, f, indent=2, ensure_ascii=False)

if __name__ == '__main__':
    main()
```

### core.py 函数签名规范

```python
from typing import TypedDict, Optional
from dataclasses import dataclass

# 输入类型: Pydantic model 或 TypedDict
# 输出类型: 明确的 dict/list/dataclass
# 错误处理: 抛出自定义异常, 不吞错误

class ProcessingError(Exception): pass
class ValidationError(ProcessingError): pass
```

## 质量标准

- 每个函数有 type hints
- 每个脚本有 `if __name__ == '__main__'` 入口 + 示例用法
- 核心算法有 docstring 说明时间/空间复杂度
- 输入校验前置，错误信息包含上下文
- 脚本可独立调用（不依赖 Claude Code 环境）
