---
title: Skill 案例资产 L3 回归提升 Batch 8-C
doc_type: workflow
module: skills-governance
topic: l3-case-asset-regressions-batch8c
status: stable
created: 2026-06-12
updated: 2026-06-12
owner: self
source: human+ai
---

# Skill 案例资产 L3 回归提升 Batch 8-C

## 1. 证据边界

本文件记录 10 个知识工程、文档处理、数据采集设计和 Skill 管理类 Skill 的 L3 回归提升。

证据等级：`L2-fixture-or-dry-run` 加本地 Python 回归测试。覆盖报告中按项目口径计为 L3。

本批次证明：

- 对应 Skill 的 `tests/cases/{case-slug}/validation.json` 字段可被本地测试读取并校验。
- 对应 Skill 的 `scenario-output.md` 保留关键结构、边界和证据标记。
- `validation.json` 中引用的 `examples/*success-case*stable.md` 文件真实存在。
- 所有新增测试可在本地 deterministic fixture 上重复运行。

本批次不证明：

- 真实知识库、真实文档库、真实爬虫、真实向量数据库或外部平台已经被读取。
- 真实生产切分、真实 schema 写入、真实聚类、真实抓取或项目级 Skill 切换已经发生。
- 真实客户证据、生产只读观察、授权 live side effect 或业务收益已经验证。

## 2. 覆盖对象

| Skill | Test File | Regression Focus |
|---|---|---|
| `kee-anchor-based-text-splitter` | `skills/kee-anchor-based-text-splitter/tests/test_kee_anchor_based_text_splitter_case_regressions.py` | OCR 锚点容错案例 validation、输出标记、success-case 链接 |
| `kee-semantic-document-chunker` | `skills/kee-semantic-document-chunker/tests/test_kee_semantic_document_chunker_case_regressions.py` | Markdown RAG 分块案例 validation、输出标记、success-case 链接 |
| `kee-taxonomy-normalizer` | `skills/kee-taxonomy-normalizer/tests/test_kee_taxonomy_normalizer_case_regressions.py` | 中英标签归一案例 validation、输出标记、success-case 链接 |
| `kee-knowledge-similarity-analyzer` | `skills/kee-knowledge-similarity-analyzer/tests/test_kee_knowledge_similarity_analyzer_case_regressions.py` | 重复冲突关系案例 validation、输出标记、success-case 链接 |
| `kee-mece-knowledge-extractor` | `skills/kee-mece-knowledge-extractor/tests/test_kee_mece_knowledge_extractor_case_regressions.py` | MECE SKU 提取案例 validation、输出标记、success-case 链接 |
| `kee-semantic-bucketer` | `skills/kee-semantic-bucketer/tests/test_kee_semantic_bucketer_case_regressions.py` | Skill 治理标签分桶案例 validation、输出标记、success-case 链接 |
| `kee-semantic-density-analyzer` | `skills/kee-semantic-density-analyzer/tests/test_kee_semantic_density_analyzer_case_regressions.py` | 知识密度热点案例 validation、输出标记、success-case 链接 |
| `com-knowledge-extractor` | `skills/com-knowledge-extractor/tests/test_com_knowledge_extractor_case_regressions.py` | 行为迁移知识提取案例 validation、输出标记、success-case 链接 |
| `data-web-scrapy-designer` | `skills/data-web-scrapy-designer/tests/test_data_web_scrapy_designer_case_regressions.py` | 评论页字段审计 PRD 案例 validation、输出标记、success-case 链接 |
| `lute-skills-manage` | `skills/lute-skills-manage/tests/test_lute_skills_manage_case_regressions.py` | 跨项目 Skill 分组案例 validation、输出标记、success-case 链接 |

## 3. 候选筛选原则

本批次选择标准：

- 已有 `tests/cases/{case-slug}/validation.json`。
- 已有 `examples/*success-case*stable.md`。
- `scenario-output.md` 中存在稳定结构标记，可做低脆弱度断言。
- Skill 属于知识工程、文档处理、数据采集设计或 Skill 管理，比纯创意生成类更适合本地结构回归。

本批次暂缓：

- 主观营销、品牌创意、文案生成和战略方向类 Skill。
- 缺少稳定 schema、关键字段或可重复结构标记的输出。

## 4. 审计结果

Batch 8-C 执行后：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 success-case 的 Skill | 81 |
| 有 `tests/cases` 的 Skill | 81 |
| 有 Python 回归测试的 Skill | 41 |
| Gate issues | 0 |

覆盖等级：

| Level | 数量 |
|---|---:|
| L0 | 0 |
| L1 | 0 |
| L2 | 40 |
| L3 | 41 |
| missing | 0 |

## 5. 本地验证

已通过的定向测试：

```bash
python3 -m pytest -q \
  skills/kee-anchor-based-text-splitter/tests/test_kee_anchor_based_text_splitter_case_regressions.py \
  skills/kee-semantic-document-chunker/tests/test_kee_semantic_document_chunker_case_regressions.py \
  skills/kee-taxonomy-normalizer/tests/test_kee_taxonomy_normalizer_case_regressions.py \
  skills/kee-knowledge-similarity-analyzer/tests/test_kee_knowledge_similarity_analyzer_case_regressions.py \
  skills/kee-mece-knowledge-extractor/tests/test_kee_mece_knowledge_extractor_case_regressions.py \
  skills/kee-semantic-bucketer/tests/test_kee_semantic_bucketer_case_regressions.py \
  skills/kee-semantic-density-analyzer/tests/test_kee_semantic_density_analyzer_case_regressions.py \
  skills/com-knowledge-extractor/tests/test_com_knowledge_extractor_case_regressions.py \
  skills/data-web-scrapy-designer/tests/test_data_web_scrapy_designer_case_regressions.py \
  skills/lute-skills-manage/tests/test_lute_skills_manage_case_regressions.py
```

结果：`20 passed`。

覆盖审计：

```bash
python3 layout/scripts/audit_skill_case_coverage.py --strict --json
```

结果：`total_skills=81`、`with_case_tests=81`、`with_success_cases=81`、`with_py_tests=41`、`L3=41`、`issue_count=0`。

## 6. 下一步

下一批 L3 应优先处理仍停留在 L2、但能定义稳定结构断言的数据洞察、产品研究、GTM、SEO 和跨境长尾分析类 Skill。纯创意和主观文案类 Skill 先补 schema 或验收字段，再进入 Python 回归批次。
