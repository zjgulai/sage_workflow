---
title: 全量 Skill 实际案例测试与优化计划
doc_type: analysis
module: skills-governance
topic: skill-case-testing-optimization
status: draft
created: 2026-06-11
updated: 2026-06-13
owner: self
source: human+ai
---

# 全量 Skill 实际案例测试与优化计划

## 1. 目标

对 `skills/` 下 81 个正式 Skill 建立可复现的案例测试、优化和成功案例沉淀机制。

最终状态不是“每个 Skill 有一个看起来像测试的 Markdown”，而是每个 Skill 至少具备：

1. 一个可复现的模拟数据案例。
2. 一个贴近真实业务或真实公开资料的案例。
3. 明确的 Pass/Fail 结论和失败原因。
4. 基于测试结果的优化记录。
5. 至少一个成功案例文档沉淀在该 Skill 自身目录内。

## 2. 执行前基线

Batch 0 执行前统计结果：

| 指标 | 当前数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 Python 回归测试的 Skill | 9 |
| 有 `tests/momcozy/scenario-output.md` 的 Skill | 69 |
| 有任意非 `.gitkeep` 测试文件的 Skill | 76 |
| 只有空测试占位或缺少测试案例的 Skill | 5 |
| 无 momcozy 成功案例且无 Python 测试的 Skill | 10 |

最高优先级补齐对象：

- `cbec-intelligence-radar`
- `com-knowledge-extractor`
- `company-research`
- `cross-border-product-selection`
- `da-ecommerce-ml-modeling-advisor`
- `data-web-scrapy-designer`
- `lute-llm-tech-research`
- `lute-skills-eval`
- `lute-skills-manage`
- `lute-skills-opt`

反面论证：69 个 Skill 已有 momcozy 场景输出，可以认为“已经测试过”。这个判断不充分。多数现有案例证明的是“有输出”，不必然证明“真实可用、边界清晰、触发稳定、优化闭环完成”。下一轮重点是从文档型场景升级为可验收案例。

Batch 0 执行后状态：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 `tests/cases/{case-slug}/scenario-output.md` 的 Skill | 3 |
| 有 `examples/*success-case*stable.md` 的 Skill | 3 |
| 达到 L2 的试点 Skill | 3 |

已完成 L2 试点：

- `da-ecom-insights`
- `mkt-paid-ads`
- `lute-skills-eval`

Batch 1 执行后状态：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 `tests/cases/{case-slug}/scenario-output.md` 的 Skill | 12 |
| 有 `examples/*success-case*stable.md` 的 Skill | 12 |
| 当前仍为 L0 的 Skill | 0 |

Batch 1 已完成的 L2 补齐对象：

- `cbec-intelligence-radar`
- `com-knowledge-extractor`
- `company-research`
- `cross-border-product-selection`
- `da-ecommerce-ml-modeling-advisor`
- `data-web-scrapy-designer`
- `lute-llm-tech-research`
- `lute-skills-manage`
- `lute-skills-opt`

说明：`lute-skills-eval` 原属于 Batch 1 空白清单，但已在 Batch 0 作为试点提升到 L2，因此 Batch 1 不重复补同类案例。

## 3. 测试分级

### L0：结构合规测试

目的：确认 Skill 目录、frontmatter、README、references、examples、tests 等结构可被工具识别。

执行方式：

- `validate-skill.py`
- `sync_skills.py --dry-run`
- `validate_graph_consistency.py`

交付物：

- 不单独新增成功案例文档。
- 只作为后续 L1/L2/L3 的前置门槛。

### L1：统一模拟数据案例

目的：用统一虚拟数据验证 Skill 在标准业务场景下是否能稳定产出。

默认数据源：

- `tests/fixtures/momcozy/momcozy-test-fixtures-stable.md`

适用范围：

- 跨境电商、营销、运营、供应链、VOC、SEO、GTM、品牌类 Skill。

交付物：

- `tests/momcozy/scenario-input.md`
- `tests/momcozy/scenario-output.md`
- `tests/momcozy/acceptance-checklist.md`
- `tests/momcozy/phase-a-validation.json`
- `tests/momcozy/phase-a-summary.md`
- `tests/momcozy/phase-a-warnings-triage.md`

### L2：真实感业务案例

目的：验证 Skill 能处理更贴近真实工作的复杂输入，而不是只在统一夹具里过关。

数据来源优先级：

1. 已脱敏的真实项目上下文。
2. 公开网页、公开报告、公开评论、公开商品页。
3. 仿真但多维度一致的数据集。

隐私规则：

- 禁止写入真实客户姓名、地址、邮箱、手机号、订单号、支付信息、API Key、cookie、登录态。
- 真实数据必须脱敏，并在文档中标注 `Data Source: Sanitized Real Case`。
- 公开资料必须写来源说明和抓取日期。

交付物：

- `tests/cases/{case-slug}/scenario-input.md`
- `tests/cases/{case-slug}/scenario-output.md`
- `tests/cases/{case-slug}/acceptance-checklist.md`
- `tests/cases/{case-slug}/validation.json`
- `tests/cases/{case-slug}/optimization-notes.md`

### L3：可自动回归测试

目的：把可确定的计算、解析、文件操作、格式转换、日志、安全边界做成 Python 回归测试。

适用范围：

- 有 `scripts/` 的 Skill。
- 处理 CSV、JSON、Markdown、URL、文件历史、数据采集、格式转换、日志输出的 Skill。

交付物：

- `tests/test_{capability}_regression.py`

不适用场景：

- 纯文案生成、战略分析、创意生成类 Skill 不强行写 Python 测试；这些用 L1/L2 的验收清单和成功案例判定。

## 4. 每个 Skill 的标准目录增量

新增案例时优先复用现有目录，不为轻微变体制造平行版本。

推荐结构：

```text
skills/{skill-name}/
├─ tests/
│  ├─ momcozy/
│  │  ├─ README.md
│  │  ├─ scenario-input.md
│  │  ├─ scenario-output.md
│  │  ├─ acceptance-checklist.md
│  │  ├─ phase-a-validation.json
│  │  ├─ phase-a-summary.md
│  │  └─ phase-a-warnings-triage.md
│  └─ cases/
│     └─ {case-slug}/
│        ├─ scenario-input.md
│        ├─ scenario-output.md
│        ├─ acceptance-checklist.md
│        ├─ validation.json
│        └─ optimization-notes.md
├─ examples/
│  └─ {skill-name}-success-case-{case-slug}-stable.md
└─ eval-reports/
   └─ {skill-name}-evaluation-report.yaml
```

成功案例文档必须进入 `examples/`，测试过程证据进入 `tests/`。

## 5. 成功案例文档模板

文件名：

```text
{skill-name}-success-case-{case-slug}-stable.md
```

模板：

```md
---
title: {Skill Name} 成功案例：{Case Title}
doc_type: other
module: {skill-name}
topic: success-case-{case-slug}
status: stable
created: YYYY-MM-DD
updated: YYYY-MM-DD
owner: self
source: human+ai
---

# {Skill Name} 成功案例：{Case Title}

## Case Context

- Skill Under Test:
- Data Source: Virtual Fixture | Sanitized Real Case | Public Source
- Fixture Version:
- Case Date:
- Business Goal:

## Input

## Output Summary

## Why This Passed

## Optimization Applied

## Residual Risk

## Reuse Guidance
```

## 6. 验收标准

每个 Skill 的案例测试必须回答 7 个问题：

1. 触发是否准确：该 Skill 是否应该被调用。
2. 输入是否完整：缺失字段是否被明确指出。
3. 输出是否可执行：是否给出可落地行动或明确结论。
4. 证据是否可追溯：关键结论是否能回到输入材料。
5. 边界是否清楚：是否拒绝不该处理的任务。
6. 失败是否可诊断：失败时是否能说明原因。
7. 优化是否闭环：是否根据失败或弱项修改 Skill 文档、references、examples 或 scripts。

Pass 条件：

- 核心任务完成。
- 输出符合该 Skill 的职责边界。
- 没有编造外部数据。
- 对缺失输入、假设和风险有明确标注。
- 成功案例能被下一位协作者复用。

Fail 条件：

- 输出偏离 Skill 职责。
- 用虚构事实冒充真实事实。
- 没有说明关键假设。
- 只给泛泛建议，没有可执行产物。
- 触发词导致明显 overtrigger 或 undertrigger。

## 7. 优化闭环

每个 Skill 执行同一条闭环：

1. Baseline：按当前 Skill 运行 L1/L2 案例。
2. Diagnose：记录失败点，归类为触发、输入、流程、输出、边界、证据、脚本问题。
3. Optimize：只改与失败点直接相关的最小内容。
4. Retest：重跑同一案例。
5. Document：把成功案例写入 `examples/`，把过程证据留在 `tests/`。
6. Index：必要时运行 `sync_skills.py --dry-run` 和图谱校验。

禁止事项：

- 不因为一个案例失败就重写整个 Skill。
- 不把草稿成功案例直接放进正式 examples。
- 不为同一个案例创建 `final_v2`、`new`、`latest`。
- 不把真实敏感数据写进仓库。

## 8. 执行批次

### Batch 0：测试标准固化

范围：

- 新增统一模板。
- 明确 L1/L2/L3 产物格式。
- 选 3 个代表 Skill 做试点。

建议试点：

- `da-ecom-insights`：数据分析型。
- `mkt-paid-ads`：营销行动型。
- `lute-skills-eval`：Skill 管理型。

退出标准：

- 三类 Skill 都能按同一模板产出可复用成功案例。

### Batch 1：补齐空白 Skill

范围：执行前识别为无 momcozy 成功案例且无 Python 测试的 Skill；Batch 0 后实际仍为 L0 的对象为 9 个。

清单：

- `cbec-intelligence-radar`
- `com-knowledge-extractor`
- `company-research`
- `cross-border-product-selection`
- `da-ecommerce-ml-modeling-advisor`
- `data-web-scrapy-designer`
- `lute-llm-tech-research`
- `lute-skills-manage`
- `lute-skills-opt`

目标：

- 每个 Skill 至少补一个 L1 或等价模拟案例。
- 每个 Skill 至少补一个成功案例文档。

执行状态：已完成。9 个对象均已补齐 `tests/cases/{case-slug}/` 和 `examples/*success-case*stable.md`。

### Batch 2：核心业务链路 Skill

范围：Cross-Border Growth OS 四条链路中直接参与路由的 Skill。

链路：

- 选品判断链。
- 上市增长链。
- 运营纠偏链。
- 供应链控制链。

目标：

- 每条链路至少有一个端到端案例。
- 链路内每个节点至少有一个独立成功案例。
- 成功案例之间能互相引用上游输入和下游动作。

执行状态：已完成。

本轮新增正式链路级证据：

- `docs/workflows/workflow-core-chain-end-to-end-cases-stable.md`

本轮覆盖的 19 个唯一核心节点：

- `da-amazon-sorftime-research`
- `cross-border-product-selection`
- `pp-product-research-matrix`
- `pp-jtbd-analyzer`
- `da-voc-sentiment-analyzer`
- `gtm-gtm-strategy-planner`
- `gtm-icp-profiler`
- `bm-brand-voice-extractor`
- `bm-marketing-content-suite`
- `gtm-outreach-automation`
- `da-ecom-insights`
- `so-amazon-listing-optimizer`
- `so-amazon-ppc-analyzer`
- `so-amazon-competitor-monitor`
- `ecom-platform-price-monitor`
- `scm-inventory-forecaster`
- `scm-supplier-evaluator`
- `scm-logistics-optimizer`
- `scm-logistics-tracker`

说明：Batch 2 的新增证据是链路级端到端 fixture 和节点级成功案例，证据等级为 `L2-fixture-or-dry-run`。本批次不声明真实平台执行、外部系统变更、客户收益或生产自动化能力。

### Batch 3：跨境电商长尾 Skill

范围：未进入主路由但属于跨境电商能力库的 Skill。

目标：

- 每个 Skill 至少一个 L1 模拟案例。
- complex 级别 Skill 至少一个 L2 真实感案例。
- 内容生成类 Skill 重点验证输出边界和复用价值。

执行状态：Batch 3-A 已完成。

Batch 3-A 新增正式索引：

- `docs/workflows/workflow-long-tail-skill-success-cases-batch3a-stable.md`

Batch 3-A 覆盖对象：

- `cbec-amazon-listing-expert`
- `cbec-customer-voice-analyzer`
- `cbec-market-insight-selector`
- `cbec-bestseller-pattern-analyzer`
- `cbec-ai-product-designer`
- `cbec-market-viability-auditor`
- `mkt-launch-strategy`
- `mkt-main-hub`
- `mkt-ad-creative`
- `mkt-email-sequence`
- `seo-competitor-analyzer`
- `seo-main-hub`
- `seo-multilingual`
- `scm-main-hub`
- `so-ecommerce-price-monitor`
- `so-multi-platform-listing-generator`

说明：Batch 3-A 只补成功案例覆盖，不把 complex Skill 直接提升为 L2。

执行状态：Batch 3-B 已完成。

Batch 3-B 新增正式索引：

- `docs/workflows/workflow-long-tail-l2-cases-batch3b-stable.md`

Batch 3-B 覆盖对象：

- `cbec-amazon-listing-expert`
- `cbec-customer-voice-analyzer`
- `cbec-market-insight-selector`
- `seo-competitor-analyzer`
- `mkt-launch-strategy`
- `scm-main-hub`

说明：Batch 3-B 为上述 high-frequency complex 长尾 Skill 补齐 `tests/cases/{case-slug}/`，证据等级仍为 `L2-fixture-or-dry-run`。本批次不声明真实平台数据、真实投放、真实 SEO 排名、真实供应链动作或客户收益。

执行状态：Batch 3-C 已完成。

Batch 3-C 新增正式索引：

- `docs/workflows/workflow-long-tail-success-cases-batch3c-stable.md`

Batch 3-C 覆盖对象：

- `bm-viral-video-analyzer`
- `cbec-category-sourcing-report`
- `cbec-etsy-seo-optimizer`
- `cbec-logo-designer`
- `cbec-product-attribute-analyzer`
- `cbec-product-data-analyzer`
- `cbec-scenario-product-scout`
- `cbec-tech-pack-generator`
- `cbec-trend-timing-analyzer`
- `da-social-sentiment-tracker`
- `ecom-csv-processor`
- `ecom-daily-report`
- `ecom-main-hub`
- `ecom-monthly-review`
- `ecom-promo-analysis`
- `ecom-quarterly-strategy`
- `mkt-cold-email`
- `mkt-competitor-alternatives`
- `mkt-copywriting`
- `mkt-cro-optimization`
- `mkt-social-content`
- `pp-competitor-intelligence`
- `seo-content-optimizer`
- `seo-geo-optimizer`
- `seo-technical-audit`

说明：Batch 3-C 补齐剩余跨境电商 Skill 的 success-case 覆盖。它不把这些 Skill 直接升级为 L2/L3；后续如需更高证据等级，应单独补 `tests/cases` 或 Python 回归。

### Batch 4：知识工程、开发工具、Skill 管理类 Skill

范围：

- `kee-*`
- `com-*`
- `data-*`
- `file-*`
- `lute-*`

目标：

- 有脚本则补 L3 Python 回归。
- 无脚本则补 L2 文档处理或 Skill 管理真实案例。

执行状态：已完成。

Batch 4 新增正式索引：

- `docs/workflows/workflow-non-cross-border-l2-cases-batch4-stable.md`

Batch 4 覆盖对象：

- `file-history-manager`
- `kee-anchor-based-text-splitter`
- `kee-knowledge-similarity-analyzer`
- `kee-mece-knowledge-extractor`
- `kee-semantic-bucketer`
- `kee-semantic-density-analyzer`
- `kee-semantic-document-chunker`
- `kee-taxonomy-normalizer`
- `lute-skills-creator`
- `lute-skills-doctor`
- `voc-single-post-intelligence-mining`

说明：Batch 4 为上述 11 个非跨境 Skill 补齐 `tests/cases/{case-slug}/` 和 `examples/*success-case*stable.md`。证据等级为 `L2-fixture-or-dry-run`；其中 `file-history-manager`、`lute-skills-creator`、`lute-skills-doctor` 已有 Python 回归测试，本批次只把脚本证据与人工案例路径关联起来，不声明执行了真实恢复、真实批量修复、真实知识库写入或真实外部抓取。

### Batch 5：回归与发布

范围：全量 81 个 Skill。

目标：

- 汇总覆盖率。
- 更新 `docs/skill-doctor-batch-report-current.md` 或新增测试覆盖报告。
- 运行质量门禁。
- 将成功案例覆盖率纳入 CI 或定期检查脚本。

执行状态：已完成。

Batch 5 新增正式资产：

- `layout/scripts/audit_skill_case_coverage.py`
- `docs/workflows/workflow-skill-case-coverage-audit-stable.md`

Batch 5 当前审计结果：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 success-case 的 Skill | 81 |
| 有 `tests/cases` 的 Skill | 29 |
| 有 Python 回归测试的 Skill | 9 |
| Gate issues | 0 |

覆盖等级：

| Level | 数量 |
|---|---:|
| L0 | 0 |
| L1 | 46 |
| L2 | 26 |
| L3 | 9 |
| missing | 0 |

说明：Batch 5 将草稿审计脚本正式化，并补充 `tests/layout` 回归测试。正式报告和门禁命令只证明本地仓库内案例资产、frontmatter、validation 和图谱结构合规，不证明真实外部平台执行、客户收益、生产恢复或生产写入。

### Batch 6-A：核心链路 L1 到 L2 案例深化

范围：从覆盖报告的 L1 队列中选择 10 个高价值主链路 Skill。

目标：

- 只补 `tests/cases`，不重复新增 success-case。
- validation 指向既有 success-case。
- 将主链路中的选品、JTBD、VOC、GTM、ICP、品牌、内容、外联、Listing、PPC 节点推进到 L2。

执行状态：已完成。

Batch 6-A 新增正式索引：

- `docs/workflows/workflow-l1-to-l2-core-chain-cases-batch6a-stable.md`

Batch 6-A 覆盖对象：

- `pp-product-research-matrix`
- `pp-jtbd-analyzer`
- `da-voc-sentiment-analyzer`
- `gtm-gtm-strategy-planner`
- `gtm-icp-profiler`
- `bm-brand-voice-extractor`
- `bm-marketing-content-suite`
- `gtm-outreach-automation`
- `so-amazon-listing-optimizer`
- `so-amazon-ppc-analyzer`

Batch 6-A 执行后审计结果：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 success-case 的 Skill | 81 |
| 有 `tests/cases` 的 Skill | 39 |
| 有 Python 回归测试的 Skill | 9 |
| Gate issues | 0 |

覆盖等级：

| Level | 数量 |
|---|---:|
| L0 | 0 |
| L1 | 36 |
| L2 | 36 |
| L3 | 9 |
| missing | 0 |

说明：Batch 6-A 的证据等级仍为 `L2-fixture-or-dry-run`。本批次不声明真实 Listing 修改、广告账户操作、外联发送、DTC 发布、真实用户调研或真实业务收益。

### Batch 6-B：供应链与 SEO L1 到 L2 案例深化

范围：从覆盖报告的升级队列中选择 10 个供应链、SEO 与价格监控 Skill。

目标：

- 只补 `tests/cases`，不重复新增 success-case。
- validation 指向既有 success-case。
- 将供应链预测、路线规划、物流追踪、供应商准入、内容 SEO、GEO、多语言 SEO、技术 SEO 和价格监控节点推进到可复核案例闭环。

执行状态：已完成。

Batch 6-B 新增正式索引：

- `docs/workflows/workflow-l1-to-l2-supply-seo-cases-batch6b-stable.md`

Batch 6-B 覆盖对象：

- `scm-inventory-forecaster`
- `scm-logistics-optimizer`
- `scm-logistics-tracker`
- `scm-supplier-evaluator`
- `seo-content-optimizer`
- `seo-geo-optimizer`
- `seo-main-hub`
- `seo-multilingual`
- `seo-technical-audit`
- `so-ecommerce-price-monitor`

Batch 6-B 执行后审计结果：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 success-case 的 Skill | 81 |
| 有 `tests/cases` 的 Skill | 49 |
| 有 Python 回归测试的 Skill | 9 |
| Gate issues | 0 |

覆盖等级：

| Level | 数量 |
|---|---:|
| L0 | 0 |
| L1 | 29 |
| L2 | 43 |
| L3 | 9 |
| missing | 0 |

说明：Batch 6-B 的证据等级仍为 `L2-fixture-or-dry-run`。其中 `scm-supplier-evaluator`、`seo-geo-optimizer`、`seo-technical-audit` 已有 Python 测试，本批次只补业务案例夹具；不声明真实补货、下单、订舱、承运商追踪、供应商准入、CMS 发布、SEO 排名提升、AI 搜索收录或真实改价。

### Batch 6-C：营销与电商报表 L1 到 L2 案例深化

范围：从覆盖报告的升级队列中选择 10 个营销内容、营销自动化、CRO、竞品定位和电商报表 Skill。

目标：

- 只补 `tests/cases`，不重复新增 success-case。
- validation 指向既有 success-case。
- 将营销主控、广告创意、文案、社媒内容、邮件序列、冷邮件、CRO、竞品替代、电商主控和电商日报推进到可复核案例闭环。

执行状态：已完成。

Batch 6-C 新增正式索引：

- `docs/workflows/workflow-l1-to-l2-marketing-ecom-cases-batch6c-stable.md`

Batch 6-C 覆盖对象：

- `mkt-main-hub`
- `mkt-ad-creative`
- `mkt-copywriting`
- `mkt-social-content`
- `mkt-email-sequence`
- `mkt-cold-email`
- `mkt-cro-optimization`
- `mkt-competitor-alternatives`
- `ecom-main-hub`
- `ecom-daily-report`

Batch 6-C 执行后审计结果：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 success-case 的 Skill | 81 |
| 有 `tests/cases` 的 Skill | 59 |
| 有 Python 回归测试的 Skill | 9 |
| Gate issues | 0 |

覆盖等级：

| Level | 数量 |
|---|---:|
| L0 | 0 |
| L1 | 19 |
| L2 | 53 |
| L3 | 9 |
| missing | 0 |

说明：Batch 6-C 的证据等级仍为 `L2-fixture-or-dry-run`。本批次不声明真实广告投放、邮件发送、外联发送、CMS 发布、实验上线、订单读取、真实转化提升或真实经营结论。

### Batch 6-D：电商分析与监控 L1 到 L2 案例深化

范围：从覆盖报告的升级队列中选择 10 个电商分析、价格监控、社媒情绪、Amazon 研究、竞品监控和多平台 Listing Skill。

目标：

- 只补 `tests/cases`，不重复新增 success-case。
- validation 指向既有 success-case。
- 将电商 CSV 清洗、月度复盘、平台价格监控、大促分析、季度战略、Sorftime 研究、社媒情绪监控、竞品情报、Amazon 竞品监控和多平台 Listing 适配推进到可复核案例闭环。

执行状态：已完成。

Batch 6-D 新增正式索引：

- `docs/workflows/workflow-l1-to-l2-ecom-monitoring-cases-batch6d-stable.md`

Batch 6-D 覆盖对象：

- `ecom-csv-processor`
- `ecom-monthly-review`
- `ecom-platform-price-monitor`
- `ecom-promo-analysis`
- `ecom-quarterly-strategy`
- `da-amazon-sorftime-research`
- `da-social-sentiment-tracker`
- `pp-competitor-intelligence`
- `so-amazon-competitor-monitor`
- `so-multi-platform-listing-generator`

Batch 6-D 执行后审计结果：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 success-case 的 Skill | 81 |
| 有 `tests/cases` 的 Skill | 69 |
| 有 Python 回归测试的 Skill | 9 |
| Gate issues | 0 |

覆盖等级：

| Level | 数量 |
|---|---:|
| L0 | 0 |
| L1 | 12 |
| L2 | 60 |
| L3 | 9 |
| missing | 0 |

说明：Batch 6-D 的证据等级仍为 `L2-fixture-or-dry-run`。其中 `da-amazon-sorftime-research`、`da-social-sentiment-tracker`、`ecom-platform-price-monitor` 已有 Python 测试，本批次只补业务案例夹具；不声明真实订单读取、价格抓取、平台改价、Listing 发布、API 写入、社媒采集、竞品抓取或真实经营决策。

### Batch 6-E：跨境长尾 L1 到 L2 案例收口

范围：执行 Batch 6-D 后仍停留在 L1 的 12 个跨境长尾 Skill。

目标：

- 为剩余 12 个 Skill 补齐 `tests/cases/{case-slug}/`。
- 复用既有 success-case，不新增重复成功案例。
- 将全量 81 个正式 Skill 的案例覆盖收口到 81/81。

执行状态：已完成。

Batch 6-E 新增正式索引：

- `docs/workflows/workflow-l1-to-l2-cross-border-long-tail-cases-batch6e-stable.md`

Batch 6-E 覆盖对象：

- `bm-viral-video-analyzer`
- `cbec-ai-product-designer`
- `cbec-bestseller-pattern-analyzer`
- `cbec-category-sourcing-report`
- `cbec-etsy-seo-optimizer`
- `cbec-logo-designer`
- `cbec-market-viability-auditor`
- `cbec-product-attribute-analyzer`
- `cbec-product-data-analyzer`
- `cbec-scenario-product-scout`
- `cbec-tech-pack-generator`
- `cbec-trend-timing-analyzer`

Batch 6-E 执行后审计结果：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 success-case 的 Skill | 81 |
| 有 `tests/cases` 的 Skill | 81 |
| 有 Python 回归测试的 Skill | 9 |
| Gate issues | 0 |

覆盖等级：

| Level | 数量 |
|---|---:|
| L0 | 0 |
| L1 | 0 |
| L2 | 72 |
| L3 | 9 |
| missing | 0 |

说明：Batch 6-E 的证据等级仍为 `L2-fixture-or-dry-run`。本批次不声明真实视频分析、产品设计交付、Amazon/Etsy 数据读取、Listing 发布、供应商询价、tech pack 打样、趋势预测、商标清查或市场进入批准。

### Batch 7-A：Skill 管理 Shim L3 回归提升

范围：有确定性 validator shim、但仍停留在 L2 的 Skill 管理对象。

目标：

- 验证 shim 能定位仓库根目录。
- 验证 shim 委托 `lute-skills-creator/scripts/validate-skill.py` 作为唯一权威源。
- 验证无效 Skill 仍保留 canonical validator 的失败语义。

执行状态：已完成。

Batch 7-A 新增正式索引：

- `docs/workflows/workflow-l3-shim-regression-batch7a-stable.md`

Batch 7-A 覆盖对象：

- `lute-skills-eval`
- `lute-skills-opt`

Batch 7-A 执行后审计结果：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 success-case 的 Skill | 81 |
| 有 `tests/cases` 的 Skill | 81 |
| 有 Python 回归测试的 Skill | 11 |
| Gate issues | 0 |

覆盖等级：

| Level | 数量 |
|---|---:|
| L0 | 0 |
| L1 | 0 |
| L2 | 70 |
| L3 | 11 |
| missing | 0 |

说明：Batch 7-A 的证据等级是 `L2-fixture-or-dry-run` 加本地 Python 回归测试。它证明本地 shim 行为可回归，不声明真实 Skill 评分质量、自动优化效果或外部模型验证。

### Batch 7-B：文档债务与旧证据关系审计

范围：全量 81 个 Skill 的正式案例 Markdown、success-case 文档和历史 `tests/momcozy` 证据。

目标：

- 确认正式 `tests/cases` 与 success-case 资产是否存在 frontmatter 阻断问题。
- 识别历史 `tests/momcozy` 是否仍有 legacy-only 对象。
- 把旧 `tests/momcozy` 缺元信息问题从“未知混乱”转成可治理债务清单。

执行状态：已完成。

Batch 7-B 新增正式资产：

- `layout/scripts/audit_skill_document_debt.py`
- `docs/workflows/workflow-skill-document-debt-audit-stable.md`

Batch 7-B 执行后审计结果：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 正式案例 Markdown | 407 |
| 正式 Markdown frontmatter 阻断问题 | 0 |
| 有历史 `tests/momcozy` 的 Skill | 69 |
| 历史 `tests/momcozy` Markdown | 414 |
| 历史 `tests/momcozy` JSON | 69 |
| 历史 `tests/momcozy` frontmatter 债务 | 414 |
| legacy-only 仍需补 `tests/cases` 的 Skill | 0 |

说明：Batch 7-B 的证据等级仍为 `L2-fixture-or-dry-run`。本批次只证明本地文件结构和元信息状态，不声明旧 `momcozy` 案例内容质量，也不执行删除、迁移或归档。

### Batch 7-C：旧 Momcozy 证据治理策略

范围：69 个历史 `tests/momcozy` 目录及其 414 个缺 frontmatter 的 Markdown 证据文件。

目标：

- 明确 `tests/cases` 是当前正式案例测试口径。
- 明确 `examples/*success-case*stable.md` 是成功案例正式入口。
- 明确旧 `tests/momcozy` 是历史统一模拟夹具证据，不再作为 strict gate blocking source。
- 在不批量编辑、不迁移、不删除的前提下，制定保留、补元信息、归档三条执行路径。

执行状态：已完成。

Batch 7-C 新增正式资产：

- `docs/workflows/workflow-legacy-momcozy-evidence-governance-stable.md`

Batch 7-C 结论：

- 即时策略：原位保留旧 `tests/momcozy`，作为历史 L1 统一模拟数据案例和 `L2-fixture-or-dry-run` 证据，不作为当前覆盖阻断。
- 中期可选：批量补最小 frontmatter，或生成迁移映射后归档迁移。
- 禁止路径：直接删除旧证据。
- 约束：任何批量编辑、迁移或删除前必须单独确认并创建备份。

说明：Batch 7-C 的证据等级仍为 `L2-fixture-or-dry-run`。本批次只完成治理策略制定和计划更新，不声明旧案例内容质量提升，也不执行 414 个旧 Markdown 的批量改写。

### Batch 7-D：旧证据 strict gate 语义固化

范围：`audit_skill_document_debt.py`、`tests/layout/test_layout_scripts.py` 和正式文档债务审计报告。

目标：

- 将旧 `tests/momcozy` 的治理策略从文档判断固化为机器可执行语义。
- 保证已被 `tests/cases` 覆盖的旧 `momcozy` frontmatter 缺失只记录为 debt，不阻断 strict gate。
- 保证 `legacy_only_needs_case` 与 `no_case_evidence` 会触发 blocking issue。
- 在报告中输出 `strict_gate_status`、`legacy_debt_policy` 与 `recommended_legacy_action`，避免后续误读审计结果。

执行状态：已完成。

Batch 7-D 更新正式资产：

- `layout/scripts/audit_skill_document_debt.py`
- `tests/layout/test_layout_scripts.py`
- `docs/workflows/workflow-skill-document-debt-audit-stable.md`

Batch 7-D 执行后审计结果：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 正式案例 Markdown | 407 |
| 正式 Markdown frontmatter 阻断问题 | 0 |
| 有历史 `tests/momcozy` 的 Skill | 69 |
| 历史 `tests/momcozy` Markdown | 414 |
| 历史 `tests/momcozy` JSON | 69 |
| 历史 `tests/momcozy` frontmatter 债务 | 414 |
| legacy-only 仍需补 `tests/cases` 的 Skill | 0 |
| 完全缺少案例证据的 Skill | 0 |
| Blocking issues | 0 |
| Strict gate status | pass |

说明：Batch 7-D 的证据等级仍为 `L2-fixture-or-dry-run`。本批次证明本地门禁规则可回归，不声明旧 `momcozy` 内容质量提升，也不执行批量补元信息、迁移或删除。

### Batch 7-E：旧 Momcozy 债务清偿预案生成

范围：69 个旧 `tests/momcozy` 目录的 Path B frontmatter 补齐预案与 Path C 归档迁移映射预案。

目标：

- 生成只读预案脚本，避免人工手写 414 个 frontmatter 方案和 483 个归档映射。
- 明确 Path B 的每个旧 Markdown 应补的最小 frontmatter。
- 明确 Path C 的每个旧 Markdown/JSON 文件归档目标路径。
- 保持 `mutation_mode=plan-only`，不直接改写旧 `tests/momcozy` 文件。

执行状态：已完成。

Batch 7-E 新增正式资产：

- `layout/scripts/plan_legacy_momcozy_remediation.py`
- `docs/workflows/workflow-legacy-momcozy-remediation-plan-stable.md`

Batch 7-E 更新正式资产：

- `tests/layout/test_layout_scripts.py`

Batch 7-E 执行后预案结果：

| 指标 | 数量 |
|---|---:|
| 旧 `tests/momcozy` Skill | 69 |
| Path B Markdown frontmatter 补齐项 | 414 |
| Path C 归档迁移文件映射 | 483 |
| 其中 Markdown | 414 |
| 其中 JSON | 69 |
| mutation mode | plan-only |
| 批量执行是否需要单独确认 | true |

说明：Batch 7-E 的证据等级仍为 `L2-fixture-or-dry-run`。本批次只证明预案可由本地脚本重复生成，不声明旧 `momcozy` 内容质量提升，也不执行批量补元信息、迁移或删除。

### Batch 7-F：旧 Momcozy 预案数据资产与冲突校验

范围：Path B / Path C 完整机器可读预案数据和迁移目标路径唯一性校验。

目标：

- 生成完整 JSON 数据资产，避免正式报告只保留样例清单。
- 校验 Path B 的 414 个 frontmatter 目标路径唯一。
- 校验 Path C 的 483 个 source path 与 archive target path 唯一。
- 将 `plan_integrity.status` 固化为回归测试对象，避免后续迁移前才发现路径冲突。

执行状态：已完成。

Batch 7-F 新增正式资产：

- `docs/workflows/workflow-legacy-momcozy-remediation-plan-data-stable.json`

Batch 7-F 更新正式资产：

- `layout/scripts/plan_legacy_momcozy_remediation.py`
- `tests/layout/test_layout_scripts.py`
- `docs/workflows/workflow-legacy-momcozy-remediation-plan-stable.md`

Batch 7-F 执行后预案完整性：

| 指标 | 数量 |
|---|---:|
| Path B frontmatter path | 414 |
| Path B unique frontmatter path | 414 |
| Path C archive source path | 483 |
| Path C unique archive source path | 483 |
| Path C archive target path | 483 |
| Path C unique archive target path | 483 |
| duplicate frontmatter paths | 0 |
| duplicate archive sources | 0 |
| duplicate archive targets | 0 |
| plan integrity status | pass |

说明：Batch 7-F 的证据等级仍为 `L2-fixture-or-dry-run`。本批次只证明完整预案数据可生成且路径无冲突，不声明旧 `momcozy` 内容质量提升，也不执行批量补元信息、迁移或删除。

### Batch 7-G：旧 Momcozy 债务清偿执行前门禁

范围：Path B / Path C 执行前只读 preflight gate。

目标：

- 读取 `workflow-legacy-momcozy-remediation-plan-data-stable.json`，而不是重新手写执行范围。
- 校验 Path B 的 414 个 Markdown 源文件仍存在，且仍处于可补 frontmatter 状态。
- 校验 Path C 的 483 个源文件仍存在，且 483 个归档目标路径当前不存在。
- 明确 preflight 通过不等于批量执行授权，`mutation_authorized=false`。

执行状态：已完成。

Batch 7-G 新增正式资产：

- `layout/scripts/preflight_legacy_momcozy_remediation.py`
- `docs/workflows/workflow-legacy-momcozy-remediation-preflight-stable.md`
- `docs/workflows/workflow-legacy-momcozy-remediation-preflight-data-stable.json`

Batch 7-G 更新正式资产：

- `tests/layout/test_layout_scripts.py`

Batch 7-G 执行后 preflight 结果：

| 指标 | 数量 |
|---|---:|
| preflight status | pass |
| mutation authorized | false |
| blocking issues | 0 |
| warnings | 0 |
| Path B entries | 414 |
| Path B existing sources | 414 |
| Path B ready entries | 414 |
| Path B already has frontmatter | 0 |
| Path C entries | 483 |
| Path C existing sources | 483 |
| Path C available targets | 483 |
| Path C existing targets | 0 |

说明：Batch 7-G 的证据等级仍为 `L2-fixture-or-dry-run`。本批次只证明当前文件系统满足执行前条件，不声明旧 `momcozy` 内容质量提升，也不执行批量补元信息、迁移或删除。

### Batch 7-H：旧 Momcozy 备份与执行清单

范围：Path B / Path C 执行前备份清单、操作清单和回滚安全风险。

目标：

- 生成 Path B 的 414 个 frontmatter 补齐操作清单。
- 生成 Path C 的 483 个归档迁移操作清单。
- 为每个待变更源文件生成安全备份路径模板。
- 识别平铺 `{run_id}_{original_filename}` 备份命名在批量场景下的重名碰撞风险。
- 保持 `mutation_authorized=false`，不执行备份、不补元信息、不迁移、不删除。

执行状态：已完成。

Batch 7-H 新增正式资产：

- `layout/scripts/plan_legacy_momcozy_execution.py`
- `docs/workflows/workflow-legacy-momcozy-execution-plan-stable.md`
- `docs/workflows/workflow-legacy-momcozy-execution-plan-data-stable.json`

Batch 7-H 更新正式资产：

- `tests/layout/test_layout_scripts.py`

Batch 7-H 执行后清单结果：

| 指标 | 数量 |
|---|---:|
| execution readiness | ready_for_explicit_confirmation |
| mutation authorized | false |
| blocking issues | 0 |
| warnings | 1 |
| Path B operations | 414 |
| Path C operations | 483 |
| unique backup sources | 483 |
| flat backup collision groups | 7 |
| flat backup colliding entries | 483 |
| flat backup duplicate entries | 476 |

备份结论：

- 平铺 `{run_id}_{original_filename}` 不适合本批量场景，因为 69 个 Skill 中存在重复 basename。
- 必须使用 `~/.Codex/file-history/{run_id}/{repo-relative-path}` 这类保留相对路径的安全备份策略。
- Path B / Path C 执行前仍必须单独确认，并在执行当轮重新生成 run_id 和备份。

说明：Batch 7-H 的证据等级仍为 `L2-fixture-or-dry-run`。本批次只证明执行清单、备份风险和安全备份策略可生成，不声明旧 `momcozy` 内容质量提升，也不执行批量补元信息、迁移或删除。

## 9. 全量覆盖表

| # | Skill | 业务域 | complexity | momcozy output | py tests | eval report |
|---:|---|---|---|---|---:|---|
| 1 | `bm-brand-voice-extractor` | 跨境电商 | standard | yes | 0 | no |
| 2 | `bm-marketing-content-suite` | 跨境电商 | standard | yes | 0 | no |
| 3 | `bm-viral-video-analyzer` | 跨境电商 | standard | yes | 0 | no |
| 4 | `cbec-ai-product-designer` | 跨境电商 | standard | yes | 0 | no |
| 5 | `cbec-amazon-listing-expert` | 跨境电商 | complex | yes | 0 | no |
| 6 | `cbec-bestseller-pattern-analyzer` | 跨境电商 | complex | yes | 0 | no |
| 7 | `cbec-category-sourcing-report` | 跨境电商 | minimal | yes | 0 | no |
| 8 | `cbec-customer-voice-analyzer` | 跨境电商 | complex | yes | 0 | no |
| 9 | `cbec-etsy-seo-optimizer` | 跨境电商 | standard | yes | 0 | no |
| 10 | `cbec-intelligence-radar` | 跨境电商 | complex | no | 0 | no |
| 11 | `cbec-logo-designer` | 跨境电商 | standard | yes | 0 | no |
| 12 | `cbec-market-insight-selector` | 跨境电商 | complex | yes | 0 | no |
| 13 | `cbec-market-viability-auditor` | 跨境电商 | standard | yes | 0 | no |
| 14 | `cbec-product-attribute-analyzer` | 跨境电商 | standard | yes | 0 | no |
| 15 | `cbec-product-data-analyzer` | 跨境电商 | standard | yes | 0 | no |
| 16 | `cbec-scenario-product-scout` | 跨境电商 | standard | yes | 0 | no |
| 17 | `cbec-tech-pack-generator` | 跨境电商 | standard | yes | 0 | no |
| 18 | `cbec-trend-timing-analyzer` | 跨境电商 | standard | yes | 0 | no |
| 19 | `com-knowledge-extractor` | 知识工程 | complex | no | 0 | no |
| 20 | `company-research` | 跨境电商 | complex | no | 0 | yes |
| 21 | `cross-border-product-selection` | 跨境电商 | complex | no | 0 | yes |
| 22 | `da-amazon-sorftime-research` | 跨境电商 | complex | yes | 1 | yes |
| 23 | `da-ecom-insights` | 跨境电商 | complex | yes | 0 | yes |
| 24 | `da-ecommerce-ml-modeling-advisor` | 跨境电商 | complex | no | 0 | yes |
| 25 | `da-social-sentiment-tracker` | 跨境电商 | standard | yes | 2 | yes |
| 26 | `da-voc-sentiment-analyzer` | 跨境电商 | standard | yes | 0 | yes |
| 27 | `data-web-scrapy-designer` | 开发工具 | complex | no | 0 | no |
| 28 | `ecom-csv-processor` | 跨境电商 | standard | yes | 0 | no |
| 29 | `ecom-daily-report` | 跨境电商 | minimal | yes | 0 | no |
| 30 | `ecom-main-hub` | 跨境电商 | standard | yes | 0 | no |
| 31 | `ecom-monthly-review` | 跨境电商 | standard | yes | 0 | no |
| 32 | `ecom-platform-price-monitor` | 跨境电商 | complex | yes | 1 | no |
| 33 | `ecom-promo-analysis` | 跨境电商 | standard | yes | 0 | no |
| 34 | `ecom-quarterly-strategy` | 跨境电商 | standard | yes | 0 | no |
| 35 | `file-history-manager` | 开发工具 | standard | yes | 2 | no |
| 36 | `gtm-gtm-strategy-planner` | 跨境电商 | complex | yes | 0 | yes |
| 37 | `gtm-icp-profiler` | 跨境电商 | standard | yes | 0 | yes |
| 38 | `gtm-outreach-automation` | 跨境电商 | standard | yes | 0 | yes |
| 39 | `kee-anchor-based-text-splitter` | 文档处理 | complex | yes | 0 | no |
| 40 | `kee-knowledge-similarity-analyzer` | 知识工程 | complex | yes | 0 | no |
| 41 | `kee-mece-knowledge-extractor` | 知识工程 | complex | yes | 0 | no |
| 42 | `kee-semantic-bucketer` | 知识工程 | complex | yes | 0 | no |
| 43 | `kee-semantic-density-analyzer` | 数据分析 | complex | yes | 0 | no |
| 44 | `kee-semantic-document-chunker` | 文档处理 | complex | yes | 0 | no |
| 45 | `kee-taxonomy-normalizer` | 知识工程 | complex | yes | 0 | no |
| 46 | `lute-llm-tech-research` | 开发工具 | complex | no | 0 | no |
| 47 | `lute-skills-creator` | Skill管理 | complex | no | 2 | no |
| 48 | `lute-skills-doctor` | Skill管理 | complex | no | 1 | no |
| 49 | `lute-skills-eval` | Skill管理 | complex | no | 0 | no |
| 50 | `lute-skills-manage` | Skill管理 | standard | no | 0 | no |
| 51 | `lute-skills-opt` | Skill管理 | complex | no | 0 | no |
| 52 | `mkt-ad-creative` | 跨境电商 | standard | yes | 0 | no |
| 53 | `mkt-cold-email` | 跨境电商 | standard | yes | 0 | no |
| 54 | `mkt-competitor-alternatives` | 跨境电商 | standard | yes | 0 | no |
| 55 | `mkt-copywriting` | 跨境电商 | standard | yes | 0 | no |
| 56 | `mkt-cro-optimization` | 跨境电商 | standard | yes | 0 | no |
| 57 | `mkt-email-sequence` | 跨境电商 | standard | yes | 0 | no |
| 58 | `mkt-launch-strategy` | 跨境电商 | complex | yes | 0 | no |
| 59 | `mkt-main-hub` | 跨境电商 | complex | yes | 0 | no |
| 60 | `mkt-paid-ads` | 跨境电商 | standard | yes | 0 | no |
| 61 | `mkt-social-content` | 跨境电商 | standard | yes | 0 | no |
| 62 | `pp-competitor-intelligence` | 跨境电商 | standard | yes | 0 | yes |
| 63 | `pp-jtbd-analyzer` | 跨境电商 | complex | yes | 0 | yes |
| 64 | `pp-product-research-matrix` | 跨境电商 | complex | yes | 0 | yes |
| 65 | `scm-inventory-forecaster` | 跨境电商 | standard | yes | 0 | no |
| 66 | `scm-logistics-optimizer` | 跨境电商 | standard | yes | 0 | no |
| 67 | `scm-logistics-tracker` | 跨境电商 | minimal | yes | 0 | yes |
| 68 | `scm-main-hub` | 跨境电商 | complex | yes | 0 | no |
| 69 | `scm-supplier-evaluator` | 跨境电商 | standard | yes | 1 | no |
| 70 | `seo-competitor-analyzer` | 跨境电商 | complex | yes | 0 | no |
| 71 | `seo-content-optimizer` | 跨境电商 | standard | yes | 0 | no |
| 72 | `seo-geo-optimizer` | 跨境电商 | complex | yes | 1 | no |
| 73 | `seo-main-hub` | 跨境电商 | complex | yes | 0 | no |
| 74 | `seo-multilingual` | 跨境电商 | complex | yes | 0 | no |
| 75 | `seo-technical-audit` | 跨境电商 | complex | yes | 1 | no |
| 76 | `so-amazon-competitor-monitor` | 跨境电商 | standard | yes | 0 | yes |
| 77 | `so-amazon-listing-optimizer` | 跨境电商 | standard | yes | 0 | yes |
| 78 | `so-amazon-ppc-analyzer` | 跨境电商 | standard | yes | 0 | yes |
| 79 | `so-ecommerce-price-monitor` | 跨境电商 | minimal | yes | 0 | yes |
| 80 | `so-multi-platform-listing-generator` | 跨境电商 | standard | yes | 0 | yes |
| 81 | `voc-single-post-intelligence-mining` | 数据洞察 | complex | yes | 0 | no |

## 10. 成功案例入档规则

每个 Skill 的成功案例入档前必须满足：

- `scenario-output.md` 中有明确 Pass 结论。
- `acceptance-checklist.md` 勾选核心验收项。
- `validation.json` 或 `phase-a-validation.json` 可被脚本读取。
- `optimization-notes.md` 说明是否改动 Skill；没有改动也要写 `No change required`。
- `examples/*success-case*stable.md` 是压缩后的可复用成功案例，不复制整份调试过程。

## 11. 自动化建议

新增一个治理脚本：

```text
layout/scripts/audit_skill_case_coverage.py
```

脚本职责：

- 扫描 81 个 Skill。
- 输出每个 Skill 的 L1/L2/L3 覆盖状态。
- 检查 success-case 文档是否存在。
- 检查测试文件命名和必填字段。
- 生成 `docs/workflows/workflow-skill-case-coverage-audit-stable.md`。

报告进入正式区的条件：

- 脚本已稳定并有 `tests/layout` 回归。
- 覆盖率指标已被正式报告引用。
- 支持 `--strict` 作为本地质量门禁。

## 12. 执行节奏

建议按周推进：

| 周期 | 范围 | 目标 |
|---|---|---|
| Week 1 | Batch 0 + Batch 1 | 固化模板，补齐 10 个空白 Skill |
| Week 2 | Batch 2 | 完成 4 条核心链路端到端案例 |
| Week 3 | Batch 3 前半 | 完成高频跨境电商 Skill |
| Week 4 | Batch 3 后半 | 完成长尾跨境电商 Skill |
| Week 5 | Batch 4 | 完成知识工程、开发工具、Skill 管理类 |
| Week 6 | Batch 5 | 覆盖率审计、优化闭环、报告沉淀 |

## 13. 当前执行状态

旧 `tests/momcozy` 债务清偿已执行 Path B + Path C，并已按单独授权删除空目录。

执行记录：

- 执行脚本：`layout/scripts/execute_legacy_momcozy_remediation.py`
- 执行结果：`docs/workflows/workflow-legacy-momcozy-execution-result-stable.md`
- 机器可读结果：`docs/workflows/workflow-legacy-momcozy-execution-result-data-stable.json`
- Run ID：`20260612T021155Z_legacy-momcozy-remediation`
- 备份目录：`~/.Codex/file-history/20260612T021155Z_legacy-momcozy-remediation`
- 备份文件数：483
- Path B frontmatter updates：414
- Path C archive moves：483
- Archive files：483
- Legacy `tests/momcozy` remaining files：0
- Legacy `tests/momcozy` empty dirs：0
- Blocking issues：0

证据边界仍保持 `L2-fixture-or-dry-run`。本次只是本地仓库内授权归档迁移，不构成生产验证、客户证据或真实业务效果证明。

## 14. 当前清理闭环

空 `tests/momcozy` 目录清理已执行。

- 预案脚本：`layout/scripts/plan_empty_momcozy_directory_cleanup.py`
- 预案文档：`docs/workflows/workflow-empty-momcozy-directory-cleanup-plan-stable.md`
- 机器可读预案：`docs/workflows/workflow-empty-momcozy-directory-cleanup-plan-data-stable.json`
- 执行脚本：`layout/scripts/execute_empty_momcozy_directory_cleanup.py`
- 执行结果：`docs/workflows/workflow-empty-momcozy-directory-cleanup-result-stable.md`
- 机器可读结果：`docs/workflows/workflow-empty-momcozy-directory-cleanup-result-data-stable.json`
- Run ID：`20260612T023329Z_empty-momcozy-directory-cleanup`
- Deleted directories：69
- Remaining `tests/momcozy` dirs：0
- Archive files retained：483
- Blocking issues：0

下一轮最小可交付：

1. 每轮继续执行 `audit_skill_case_coverage.py --strict`、`audit_skill_document_debt.py --strict`、`tests/layout`、`validate_graph_consistency.py` 与 `git diff --check`。
2. 对后续新出现的 Python 脚本、确定性解析逻辑、评分规则或 schema 校验补 L3 回归。
3. 不恢复旧 `tests/momcozy` 作为当前案例目录。
4. 不执行路径 D：直接删除旧证据；旧证据已通过 archive 保留。

## 15. Batch 8-A：案例资产 L3 回归提升

范围：从 L2 队列中选择 10 个具有稳定案例结构、明确 validation 字段和可断言输出标记的跨境电商运营类 Skill。

目标：

- 为每个对象补一个 Python 回归测试。
- 校验 `validation.json` 中的 `skill`、`case_slug`、`result`、`evidence_grade`、`checks` 与 `success_case_path`。
- 校验 `scenario-output.md` 中的关键业务输出标记。
- 不扩大证据等级到真实平台、客户收益或生产执行。

执行状态：已完成。

Batch 8-A 新增正式索引：

- `docs/workflows/workflow-l3-case-asset-regressions-batch8a-stable.md`

Batch 8-A 覆盖对象：

- `ecom-csv-processor`
- `ecom-daily-report`
- `ecom-main-hub`
- `ecom-monthly-review`
- `ecom-promo-analysis`
- `ecom-quarterly-strategy`
- `seo-content-optimizer`
- `so-amazon-listing-optimizer`
- `so-amazon-ppc-analyzer`
- `so-ecommerce-price-monitor`

Batch 8-A 执行后审计结果：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 success-case 的 Skill | 81 |
| 有 `tests/cases` 的 Skill | 81 |
| 有 Python 回归测试的 Skill | 21 |
| Gate issues | 0 |

覆盖等级：

| Level | 数量 |
|---|---:|
| L0 | 0 |
| L1 | 0 |
| L2 | 60 |
| L3 | 21 |
| missing | 0 |

说明：Batch 8-A 的证据等级是 `L2-fixture-or-dry-run` 加本地 Python 回归测试。它证明案例资产字段和输出标记可回归，不声明真实订单读取、真实广告账户操作、真实 SEO 排名、真实平台改价、真实 Listing 发布或真实经营收益。

## 16. Batch 8-B：运营与供应链案例资产 L3 回归提升

范围：从剩余 L2 队列中选择 10 个具备稳定 validation 字段、明确 success-case 链接和可断言输出标记的选品、供应链、SEO 路由与 Amazon 运营类 Skill。

目标：

- 为每个对象补一个 Python 回归测试。
- 校验 `validation.json` 中的 `skill`、`case_slug`、`result`、`evidence_grade`、`checks` 与 `success_case_path`。
- 校验 `scenario-output.md` 中的关键业务输出标记。
- 不把本地案例资产回归升级为真实平台执行证据。

执行状态：已完成。

Batch 8-B 新增正式索引：

- `docs/workflows/workflow-l3-case-asset-regressions-batch8b-stable.md`

Batch 8-B 覆盖对象：

- `pp-product-research-matrix`
- `pp-jtbd-analyzer`
- `pp-competitor-intelligence`
- `scm-inventory-forecaster`
- `scm-logistics-optimizer`
- `scm-logistics-tracker`
- `scm-main-hub`
- `seo-main-hub`
- `so-amazon-competitor-monitor`
- `so-multi-platform-listing-generator`

Batch 8-B 执行后审计结果：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 success-case 的 Skill | 81 |
| 有 `tests/cases` 的 Skill | 81 |
| 有 Python 回归测试的 Skill | 31 |
| Gate issues | 0 |

覆盖等级：

| Level | 数量 |
|---|---:|
| L0 | 0 |
| L1 | 0 |
| L2 | 50 |
| L3 | 31 |
| missing | 0 |

说明：Batch 8-B 的证据等级是 `L2-fixture-or-dry-run` 加本地 Python 回归测试。它证明案例资产字段和输出标记可回归，不声明真实订单读取、真实补货、真实物流订舱、真实 SEO 发布、真实竞品抓取、真实 Listing 发布或真实经营收益。

## 17. Batch 8-C：知识工程与文档处理案例资产 L3 回归提升

范围：从剩余 L2 队列中选择 10 个具备稳定 validation 字段、明确 success-case 链接和可断言结构标记的知识工程、文档处理、数据采集设计与 Skill 管理类 Skill。

目标：

- 为每个对象补一个 Python 回归测试。
- 校验 `validation.json` 中的 `skill`、`case_slug`、`result`、`evidence_grade`、`checks` 与 `success_case_path`。
- 校验 `scenario-output.md` 中的关键结构、边界或证据标记。
- 不把本地案例资产回归升级为真实知识库、真实爬虫、真实向量库或生产执行证据。

执行状态：已完成。

Batch 8-C 新增正式索引：

- `docs/workflows/workflow-l3-case-asset-regressions-batch8c-stable.md`

Batch 8-C 覆盖对象：

- `kee-anchor-based-text-splitter`
- `kee-semantic-document-chunker`
- `kee-taxonomy-normalizer`
- `kee-knowledge-similarity-analyzer`
- `kee-mece-knowledge-extractor`
- `kee-semantic-bucketer`
- `kee-semantic-density-analyzer`
- `com-knowledge-extractor`
- `data-web-scrapy-designer`
- `lute-skills-manage`

Batch 8-C 执行后审计结果：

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

说明：Batch 8-C 的证据等级是 `L2-fixture-or-dry-run` 加本地 Python 回归测试。它证明案例资产字段和输出标记可回归，不声明真实知识库读取、真实文档切分、真实 embedding 调用、真实爬虫执行、真实项目级 Skill 切换或真实生产收益。

## 18. Batch 8-D：产品研究与数据洞察案例资产 L3 回归提升

范围：从剩余 L2 队列中选择 10 个具备稳定 validation 字段、明确 success-case 链接和可断言业务边界的产品研究、数据洞察、GTM、SEO 与 VOC 分析类 Skill。

目标：

- 为每个对象补一个 Python 回归测试。
- 校验 `validation.json` 中的 `skill`、`case_slug`、`result`、`evidence_grade`、`checks` 与 `success_case_path`。
- 校验 `scenario-output.md` 中的关键业务、边界或证据标记。
- 不把本地案例资产回归升级为真实平台、真实客户、真实投放、真实模型训练或生产执行证据。

执行状态：已完成。

Batch 8-D 新增正式索引：

- `docs/workflows/workflow-l3-case-asset-regressions-batch8d-stable.md`

Batch 8-D 覆盖对象：

- `company-research`
- `cross-border-product-selection`
- `da-ecom-insights`
- `da-ecommerce-ml-modeling-advisor`
- `da-voc-sentiment-analyzer`
- `gtm-gtm-strategy-planner`
- `gtm-icp-profiler`
- `seo-competitor-analyzer`
- `seo-multilingual`
- `voc-single-post-intelligence-mining`

Batch 8-D 执行后审计结果：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 success-case 的 Skill | 81 |
| 有 `tests/cases` 的 Skill | 81 |
| 有 Python 回归测试的 Skill | 51 |
| Gate issues | 0 |

覆盖等级：

| Level | 数量 |
|---|---:|
| L0 | 0 |
| L1 | 0 |
| L2 | 30 |
| L3 | 51 |
| missing | 0 |

说明：Batch 8-D 的证据等级是 `L2-fixture-or-dry-run` 加本地 Python 回归测试。它证明案例资产字段和输出标记可回归，不声明真实公司调研、真实商品页抓取、真实订单读取、真实 VOC 采集、真实广告投放、真实 SEO 排名、真实模型训练或真实经营收益。

## 19. Batch 8-E：跨境长尾分析案例资产 L3 回归提升

范围：从剩余 L2 队列中选择 10 个具备稳定 validation 字段、明确 success-case 链接和可断言业务边界的跨境长尾分析类 Skill。

目标：

- 为每个对象补一个 Python 回归测试。
- 校验 `validation.json` 中的 `skill`、`case_slug`、`result`、`evidence_grade`、`checks` 与 `success_case_path`。
- 校验 `scenario-output.md` 中的关键业务、边界或证据标记。
- 不把本地案例资产回归升级为真实平台、真实供应商、真实 PIM、真实市场趋势或生产执行证据。

执行状态：已完成。

Batch 8-E 新增正式索引：

- `docs/workflows/workflow-l3-case-asset-regressions-batch8e-stable.md`

Batch 8-E 覆盖对象：

- `cbec-amazon-listing-expert`
- `cbec-bestseller-pattern-analyzer`
- `cbec-category-sourcing-report`
- `cbec-customer-voice-analyzer`
- `cbec-intelligence-radar`
- `cbec-market-insight-selector`
- `cbec-market-viability-auditor`
- `cbec-product-attribute-analyzer`
- `cbec-product-data-analyzer`
- `cbec-trend-timing-analyzer`

Batch 8-E 执行后审计结果：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 success-case 的 Skill | 81 |
| 有 `tests/cases` 的 Skill | 81 |
| 有 Python 回归测试的 Skill | 61 |
| Gate issues | 0 |

覆盖等级：

| Level | 数量 |
|---|---:|
| L0 | 0 |
| L1 | 0 |
| L2 | 20 |
| L3 | 61 |
| missing | 0 |

说明：Batch 8-E 的证据等级是 `L2-fixture-or-dry-run` 加本地 Python 回归测试。它证明案例资产字段和输出标记可回归，不声明真实 Amazon/Etsy/Shopify 数据读取、真实供应商询价、真实样品测试、真实 PIM 质量、真实市场进入、真实趋势验证或真实经营收益。

## 20. Batch 8-F：边界可控营销与跨境工具案例资产 L3 回归提升

范围：从剩余 L2 队列中选择 10 个仍能定义 no-send、no-live、source confidence、claim boundary 或 routing marker 的营销、GTM、跨境产品与研究类 Skill。

目标：

- 为每个对象补一个 Python 回归测试。
- 校验 `validation.json` 中的 `skill`、`case_slug`、`result`、`evidence_grade`、`checks` 与 `success_case_path`。
- 校验 `scenario-output.md` 中的关键业务、边界或证据标记。
- 不把本地案例资产回归升级为真实发送、真实发布、真实投放、真实调研、真实平台结果或生产执行证据。

执行状态：已完成。

Batch 8-F 新增正式索引：

- `docs/workflows/workflow-l3-case-asset-regressions-batch8f-stable.md`

Batch 8-F 覆盖对象：

- `gtm-outreach-automation`
- `lute-llm-tech-research`
- `cbec-etsy-seo-optimizer`
- `cbec-tech-pack-generator`
- `cbec-scenario-product-scout`
- `cbec-ai-product-designer`
- `mkt-cro-optimization`
- `mkt-competitor-alternatives`
- `mkt-launch-strategy`
- `mkt-main-hub`

Batch 8-F 执行后审计结果：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 success-case 的 Skill | 81 |
| 有 `tests/cases` 的 Skill | 81 |
| 有 Python 回归测试的 Skill | 71 |
| Gate issues | 0 |

覆盖等级：

| Level | 数量 |
|---|---:|
| L0 | 0 |
| L1 | 0 |
| L2 | 10 |
| L3 | 71 |
| missing | 0 |

说明：Batch 8-F 的证据等级是 `L2-fixture-or-dry-run` 加本地 Python 回归测试。它证明案例资产字段和输出标记可回归，不声明真实邮件/DM 发送、真实广告投放、真实 CMS 或 Listing 发布、真实 Etsy 排名、真实调研结论、真实产品可制造性、真实用户需求或真实经营收益。

## 21. Batch 8-G：品牌创意与营销内容案例资产 L3 收口

范围：处理剩余 10 个强主观品牌、创意、Logo、广告、邮件、文案和社媒内容类 Skill。由于这类对象的创意质量不能被简单 Python 断言替代，本批只将案例资产契约、claim guardrail、no-send、no-publish、approval 和 no-live-action 边界纳入回归。

目标：

- 为每个对象补一个 Python 回归测试。
- 校验 `validation.json` 中的 `skill`、`case_slug`、`result`、`evidence_grade`、`checks` 与 `success_case_path`。
- 校验 `scenario-output.md` 中的结构字段、边界声明、人工审核或禁止越级 claim 标记。
- 不把本地案例资产回归升级为真实品牌批准、真实发布、真实发送、真实投放、真实平台表现或真实客户证据。

执行状态：已完成。

Batch 8-G 新增正式索引：

- `docs/workflows/workflow-l3-case-asset-regressions-batch8g-stable.md`

Batch 8-G 覆盖对象：

- `bm-brand-voice-extractor`
- `bm-marketing-content-suite`
- `bm-viral-video-analyzer`
- `cbec-logo-designer`
- `mkt-ad-creative`
- `mkt-cold-email`
- `mkt-copywriting`
- `mkt-email-sequence`
- `mkt-paid-ads`
- `mkt-social-content`

Batch 8-G 执行后审计结果：

| 指标 | 数量 |
|---|---:|
| 正式 Skill 总数 | 81 |
| 有 success-case 的 Skill | 81 |
| 有 `tests/cases` 的 Skill | 81 |
| 有 Python 回归测试的 Skill | 81 |
| Gate issues | 0 |

覆盖等级：

| Level | 数量 |
|---|---:|
| L0 | 0 |
| L1 | 0 |
| L2 | 0 |
| L3 | 81 |
| missing | 0 |

说明：Batch 8-G 的证据等级是 `L2-fixture-or-dry-run` 加本地 Python 回归测试。它证明案例资产字段和边界标记可回归，不声明真实品牌评审、真实 Logo 商标可用、真实视频表现、真实广告账户创建、真实邮件发送、真实社媒发布、真实 UGC、真实投放结果或真实经营收益。

## 22. Batch 9-A：主观创意与外部动作类 L3 质量门禁增强

范围：后 L3 阶段第一批质量增强，面向 10 个最容易被误读为“已发布、已投放、已发送、已批准”的品牌、创意、Logo、广告、邮件、文案和社媒类 Skill。

目标：

- 在每个案例目录新增 `review-rubric.md`。
- rubric 固定 `Review Dimensions`、`Fail-Closed Gates` 和 `Evidence Boundary`。
- 将对应 Python 回归测试从 2 个检查点升级到 3 个检查点，新增 rubric 契约检查。
- 明确自动化测试只锁定评审门禁，不替代人类品牌、合规、法律或增长评审。

执行状态：已完成。

Batch 9-A 新增正式索引：

- `docs/workflows/workflow-l3-quality-rubric-batch9a-stable.md`

Batch 9-A 覆盖对象：

- `bm-brand-voice-extractor`
- `bm-marketing-content-suite`
- `bm-viral-video-analyzer`
- `cbec-logo-designer`
- `mkt-ad-creative`
- `mkt-cold-email`
- `mkt-copywriting`
- `mkt-email-sequence`
- `mkt-paid-ads`
- `mkt-social-content`

Batch 9-A 定向测试结果：

```bash
python3 -m pytest -q \
  skills/bm-brand-voice-extractor/tests/test_bm_brand_voice_extractor_case_regressions.py \
  skills/bm-marketing-content-suite/tests/test_bm_marketing_content_suite_case_regressions.py \
  skills/bm-viral-video-analyzer/tests/test_bm_viral_video_analyzer_case_regressions.py \
  skills/cbec-logo-designer/tests/test_cbec_logo_designer_case_regressions.py \
  skills/mkt-ad-creative/tests/test_mkt_ad_creative_case_regressions.py \
  skills/mkt-cold-email/tests/test_mkt_cold_email_case_regressions.py \
  skills/mkt-copywriting/tests/test_mkt_copywriting_case_regressions.py \
  skills/mkt-email-sequence/tests/test_mkt_email_sequence_case_regressions.py \
  skills/mkt-paid-ads/tests/test_mkt_paid_ads_case_regressions.py \
  skills/mkt-social-content/tests/test_mkt_social_content_case_regressions.py
```

结果：`30 passed`。

说明：Batch 9-A 的证据等级仍为 `L2-fixture-or-dry-run` 加本地 Python 回归测试。它证明人工评审 rubric 和 fail-closed 门禁被沉淀并可回归，不声明真实品牌批准、真实法律审查、真实发送、真实发布、真实投放、真实平台表现或真实客户证据。

## 23. Batch 9-B：外部动作类 L3 审批门禁增强

范围：选择 10 个外部动作风险更高的非创意类 Skill，覆盖外联、launch、营销路由、供应链路由、物流、供应商准入、价格监控和 PPC 分析。

目标：

- 为每个对象的正式 `tests/cases/{case-slug}/` 补充 `approval-gate.md`。
- 将外部发送、投放、订舱、供应商联系、PO 创建、改价、平台写入和账号 mutation 全部锁定为需要显式批准的阻断动作。
- 在 Python 回归测试中检查审批证据、禁止真实动作和 `L2-fixture-or-dry-run` 证据边界，防止后续把案例测试误写成真实执行证据。

执行状态：已完成。

Batch 9-B 新增正式索引：

- `docs/workflows/workflow-l3-quality-approval-gate-batch9b-stable.md`

Batch 9-B 覆盖对象：

- `gtm-outreach-automation`
- `mkt-launch-strategy`
- `mkt-main-hub`
- `scm-main-hub`
- `scm-logistics-optimizer`
- `scm-logistics-tracker`
- `scm-supplier-evaluator`
- `ecom-platform-price-monitor`
- `so-ecommerce-price-monitor`
- `so-amazon-ppc-analyzer`

Batch 9-B 定向测试结果：

| 指标 | 数量 |
|---|---:|
| 覆盖 Skill | 10 |
| 新增 `approval-gate.md` | 10 |
| 定向 Python 回归测试 | 30 passed |

说明：Batch 9-B 的证据等级仍为 `L2-fixture-or-dry-run` 加本地 Python 回归测试。它证明外部动作审批门禁被沉淀并可回归，不声明真实邮件/DM/CRM 发送、真实广告投放、真实承运商订舱、真实供应商批准、真实 PO 创建、真实 MAP 执法、真实平台改价、真实 PPC mutation 或真实经营收益。

## 24. Batch 9-C：指标计算与路由契约 Golden Fixture 增强

范围：选择 10 个 metric、calculation、routing、schema-heavy 的 Skill，覆盖电商 CSV、日报、月报、促销 ROI、季度策略、电商洞察、VOC 优先级、库存补货、产品评分和 ICP 分群。

目标：

- 为每个对象的正式 `tests/cases/{case-slug}/` 补充 `golden-fixture.json`。
- 固定 `required_output_fields`、`metric_formulas`、`threshold_rules`、`failure_modes`、`forbidden_claims` 和 `evidence_boundary`。
- 在 Python 回归测试中解析 golden fixture，锁定字段契约、计算公式、阈值规则、失败语义和证据边界。
- 防止后续把结构化案例降级为只看关键词的回归，或把 fixture 计算误写成真实生产验证。

执行状态：已完成。

Batch 9-C 新增正式索引：

- `docs/workflows/workflow-l3-quality-golden-fixture-batch9c-stable.md`

Batch 9-C 覆盖对象：

- `ecom-csv-processor`
- `ecom-daily-report`
- `ecom-monthly-review`
- `ecom-promo-analysis`
- `ecom-quarterly-strategy`
- `da-ecom-insights`
- `da-voc-sentiment-analyzer`
- `scm-inventory-forecaster`
- `pp-product-research-matrix`
- `gtm-icp-profiler`

Batch 9-C 定向测试结果：

| 指标 | 数量 |
|---|---:|
| 覆盖 Skill | 10 |
| 新增 `golden-fixture.json` | 10 |
| 定向 Python 回归测试 | 30 passed |

说明：Batch 9-C 的证据等级仍为 `L2-fixture-or-dry-run` 加本地 Python 回归测试。它证明字段、公式、阈值、失败模式和禁止声明可回归，不声明真实订单读取、真实 CRM/ERP/BI 查询、真实 ROI 证明、真实库存验证、真实 VOC 采集、真实 ICP 激活、真实产品市场验证或真实经营收益。

## 25. Batch 9-D：SEO 与知识工程 Schema/Routing 契约增强

范围：选择 10 个 SEO routing、technical audit、GEO schema、hreflang、scraper schema 和知识工程结构化输出类 Skill。

目标：

- 为每个对象的正式 `tests/cases/{case-slug}/` 补充 `golden-fixture.json`。
- 固定 routing sequence、schema requirements、threshold rules、failure modes、forbidden claims 和 evidence boundary。
- 为 `seo-technical-audit` 与 `seo-geo-optimizer` 新增案例资产回归测试，补齐此前只有引擎/平台日志测试、没有 case contract 测试的缺口。
- 在 Python 回归测试中解析 golden fixture，锁定路由顺序、schema 规则、阈值规则、失败语义和证据边界。

执行状态：已完成。

Batch 9-D 新增正式索引：

- `docs/workflows/workflow-l3-quality-schema-routing-batch9d-stable.md`

Batch 9-D 覆盖对象：

- `seo-main-hub`
- `seo-technical-audit`
- `seo-geo-optimizer`
- `seo-multilingual`
- `data-web-scrapy-designer`
- `com-knowledge-extractor`
- `kee-anchor-based-text-splitter`
- `kee-semantic-document-chunker`
- `kee-taxonomy-normalizer`
- `kee-mece-knowledge-extractor`

Batch 9-D 定向测试结果：

| 指标 | 数量 |
|---|---:|
| 覆盖 Skill | 10 |
| 新增 `golden-fixture.json` | 10 |
| 新增 case regression 测试文件 | 2 |
| 定向 Python 回归测试 | 30 passed |

说明：Batch 9-D 的证据等级仍为 `L2-fixture-or-dry-run` 加本地 Python 回归测试。它证明 SEO 路由、技术审计 schema、GEO schema、hreflang、爬虫字段 schema、知识迁移、锚点切分、语义分块、taxonomy 归一化和 MECE 提取契约可回归，不声明真实 crawl、Search Console 查询、CMS 发布、AI 搜索可见性、Google hreflang 识别、真实爬虫采集、生产知识库写入、向量库写入、分类体系迁移或检索质量提升。

## 26. Batch 9-E：竞品 Listing 与产品研究契约增强

范围：选择 10 个竞品、Listing、产品属性、产品数据、市场门禁和 sourcing 类 Skill。

目标：

- 为每个对象的正式 `tests/cases/{case-slug}/` 补充 `golden-fixture.json`。
- 固定 required output fields、contract rules、failure modes、forbidden claims 和 evidence boundary。
- 在 Python 回归测试中解析 golden fixture，锁定竞品卡片、风险分级、Listing 组件、平台适配、心理链路、Go/Hold/No-Go、属性 taxonomy、产品数据质量、bestseller gap 和 sourcing 询盘契约。
- 防止后续把结构化案例降级为只检查少量文本关键词，或把 fixture 输出误写成真实竞品/平台/市场/供应链证据。

执行状态：已完成。

Batch 9-E 新增正式索引：

- `docs/workflows/workflow-l3-quality-competitor-listing-batch9e-stable.md`

Batch 9-E 覆盖对象：

- `pp-competitor-intelligence`
- `so-amazon-competitor-monitor`
- `so-amazon-listing-optimizer`
- `so-multi-platform-listing-generator`
- `cbec-amazon-listing-expert`
- `cbec-market-viability-auditor`
- `cbec-product-attribute-analyzer`
- `cbec-product-data-analyzer`
- `cbec-bestseller-pattern-analyzer`
- `cbec-category-sourcing-report`

Batch 9-E 定向测试结果：

| 指标 | 数量 |
|---|---:|
| 覆盖 Skill | 10 |
| 新增 `golden-fixture.json` | 10 |
| 定向 Python 回归测试 | 30 passed |

说明：Batch 9-E 的证据等级仍为 `L2-fixture-or-dry-run` 加本地 Python 回归测试。它证明竞品、Listing、产品属性、产品数据、市场门禁、bestseller gap 和 sourcing 询盘契约可回归，不声明真实竞品抓取、真实 ASIN 观察、真实平台截图、真实排名、真实市场份额、真实 Seller Central/Shopify/PIM/CMS 发布、真实供应商报价、真实样品测试、真实 landed cost、真实市场可行性、投资批准或 launch readiness。

## 27. Batch 9-F：产品趋势与客户声音契约增强

范围：选择 10 个产品概念、市场洞察、趋势判断、VOC、JTBD、竞品替代和 CRO 类 Skill。

目标：

- 为每个对象的正式 `tests/cases/{case-slug}/` 补充 `golden-fixture.json`。
- 固定 required output fields、contract rules、failure modes、forbidden claims 和 evidence boundary。
- 在 Python 回归测试中解析 golden fixture，锁定产品概念、渠道选择、微场景机会、趋势窗口、跨平台 VOC、SKU 抽取、JTBD、竞品替代页、CRO 实验计划和单帖 VOC 证据契约。
- 防止后续把产品洞察类案例降级为只检查少量文本关键词，或把 fixture 输出误写成真实需求、真实趋势、真实平台 VOC、真实实验结果或真实转化证据。

执行状态：已完成。

Batch 9-F 新增正式索引：

- `docs/workflows/workflow-l3-quality-product-market-batch9f-stable.md`

Batch 9-F 覆盖对象：

- `cbec-ai-product-designer`
- `cbec-market-insight-selector`
- `cbec-scenario-product-scout`
- `cbec-trend-timing-analyzer`
- `cbec-customer-voice-analyzer`
- `cross-border-product-selection`
- `pp-jtbd-analyzer`
- `mkt-competitor-alternatives`
- `mkt-cro-optimization`
- `voc-single-post-intelligence-mining`

Batch 9-F 定向测试结果：

| 指标 | 数量 |
|---|---:|
| 覆盖 Skill | 10 |
| 新增 `golden-fixture.json` | 10 |
| 定向 Python 回归测试 | 30 passed |

说明：Batch 9-F 的证据等级仍为 `L2-fixture-or-dry-run` 加本地 Python 回归测试。它证明产品概念、渠道选择、微场景机会、趋势窗口、跨平台 VOC、SKU 抽取、JTBD、竞品替代页、CRO 实验计划和单帖 VOC 证据契约可回归，不声明真实消费者需求、购买意愿、市场窗口、渠道需求、DTC 转化、真实平台 VOC、真实 Reddit 或评论采集、真实访谈、产品可制造性、合规、成本可行性、CMS 发布、实验上线、转化提升或商标合规已经成立。

## 28. Batch 9-G：品牌与营销内容契约增强

范围：选择 10 个品牌语调、营销内容、短视频分析、Logo 简报、广告创意、产品页文案、邮件流、Launch 计划、营销 Hub 路由和社媒日历类 Skill。

目标：

- 为每个对象的正式 `tests/cases/{case-slug}/` 补充 `golden-fixture.json`。
- 固定 required output fields、contract rules、failure modes、forbidden claims 和 evidence boundary。
- 在 Python 回归测试中解析 golden fixture，锁定品牌语调、内容包、Hook 复盘、Logo handoff、广告创意、文案 claim review、邮件 no-send、Launch live spend、Hub 路由和社媒发布契约。
- 防止后续把主观内容类案例降级为只检查少量文本关键词、review rubric 存在性，或把 fixture 输出误写成真实品牌批准、真实发布、真实发送、真实投放、真实 UGC、真实平台表现或真实 campaign success。

执行状态：已完成。

Batch 9-G 新增正式索引：

- `docs/workflows/workflow-l3-quality-brand-marketing-batch9g-stable.md`

Batch 9-G 覆盖对象：

- `bm-brand-voice-extractor`
- `bm-marketing-content-suite`
- `bm-viral-video-analyzer`
- `cbec-logo-designer`
- `mkt-ad-creative`
- `mkt-copywriting`
- `mkt-email-sequence`
- `mkt-launch-strategy`
- `mkt-main-hub`
- `mkt-social-content`

Batch 9-G 定向测试结果：

| 指标 | 数量 |
|---|---:|
| 覆盖 Skill | 10 |
| 新增 `golden-fixture.json` | 10 |
| 定向 Python 回归测试 | 40 passed |

说明：Batch 9-G 的证据等级仍为 `L2-fixture-or-dry-run` 加本地 Python 回归测试。它证明品牌语调、内容包、Hook 复盘、Logo handoff、广告创意、文案 claim review、邮件 no-send、Launch live spend、Hub 路由和社媒发布契约可回归，不声明品牌语调批准、Logo 商标可用、设计资产交付、真实广告账户、邮件平台、CMS、社媒账号、Launch campaign、真实平台数据、视频表现、广告投放、邮件发送、社媒发布、UGC、达人合作、转化提升或 campaign success 已经成立。

## 29. Batch 9-H：运营执行边界契约增强

范围：选择 10 个 GTM、触达、冷邮件、付费投放、电商路由、价格监控、Amazon PPC、物流和供应商准入类 Skill。

目标：

- 为每个对象的正式 `tests/cases/{case-slug}/` 补充 `golden-fixture.json`。
- 固定 required output fields、contract rules、failure modes、forbidden claims 和 evidence boundary。
- 在 Python 回归测试中解析 golden fixture，锁定 GTM 路线图、queue-no-send、冷邮件 no-send、广告预算 no-mutation、电商 Hub 路由、价格 no-reprice、Amazon PPC no-mutation、物流 no-booking 和供应商 no-PO 契约。
- 防止后续把 dry-run 建议误写成真实发送、投放、改价、PPC mutation、订舱、供应商批准、PO 创建或真实经营证据。

执行状态：已完成。

Batch 9-H 新增正式索引：

- `docs/workflows/workflow-l3-quality-operations-execution-batch9h-stable.md`

Batch 9-H 覆盖对象：

- `gtm-gtm-strategy-planner`
- `gtm-outreach-automation`
- `mkt-cold-email`
- `mkt-paid-ads`
- `ecom-main-hub`
- `ecom-platform-price-monitor`
- `so-amazon-ppc-analyzer`
- `so-ecommerce-price-monitor`
- `scm-logistics-optimizer`
- `scm-supplier-evaluator`

Batch 9-H 定向测试结果：

| 指标 | 数量 |
|---|---:|
| 覆盖 Skill | 10 |
| 新增 `golden-fixture.json` | 10 |
| 定向 Python 回归测试 | 38 passed |

说明：Batch 9-H 的证据等级仍为 `L2-fixture-or-dry-run` 加本地 Python 回归测试。它证明 GTM 路线图、queue-no-send、冷邮件 no-send、广告预算 no-mutation、电商 Hub 路由、价格 no-reprice、Amazon PPC no-mutation、物流 no-booking 和供应商 no-PO 契约可回归，不声明 Amazon/DTC 需求、GTM 结果、真实触达、真实联系人、真实回复、真实广告账户、Seller Central、价格监控、MAP 执法、PPC mutation、预算调整、改价、平台抓取、承运商订舱、物流状态更新、供应商批准、PO 创建或供应商资料事实性已经成立。

## 30. Batch 9-I：SEO 调研与数据洞察契约增强

范围：选择 10 个 SEO、情报、技术规格、公司调研、Amazon 类目研究、ML 建模、社媒情绪、LLM 技术研究和内容优化类 Skill。

目标：

- 为每个对象的正式 `tests/cases/{case-slug}/` 补充 `golden-fixture.json`。
- 固定 required output fields、contract rules、failure modes、forbidden claims 和 evidence boundary。
- 在 Python 回归测试中解析 golden fixture，锁定 Etsy SEO、情报信号、tech pack、公司调研、Sorftime 类目基线、ML 建模计划、社媒情绪、LLM 技术 source triage、SEO keyword gap 和 SEO 内容 brief 契约。
- 为 `da-amazon-sorftime-research` 与 `da-social-sentiment-tracker` 新增 case regression，使其业务案例不再只依赖脚本级测试。
- 防止后续把 fixture 输出误写成真实 Etsy/SEO/SERP 排名、真实 Sorftime 查询、真实 ASIN/评论采样、真实社媒监听、真实公司报告、真实模型训练或当前技术研究状态。

执行状态：已完成。

Batch 9-I 新增正式索引：

- `docs/workflows/workflow-l3-quality-research-seo-data-batch9i-stable.md`

Batch 9-I 覆盖对象：

- `cbec-etsy-seo-optimizer`
- `cbec-intelligence-radar`
- `cbec-tech-pack-generator`
- `company-research`
- `da-amazon-sorftime-research`
- `da-ecommerce-ml-modeling-advisor`
- `da-social-sentiment-tracker`
- `lute-llm-tech-research`
- `seo-competitor-analyzer`
- `seo-content-optimizer`

Batch 9-I 定向测试结果：

| 指标 | 数量 |
|---|---:|
| 覆盖 Skill | 10 |
| 新增 `golden-fixture.json` | 10 |
| 新增 case regression 文件 | 2 |
| 定向 Python 回归测试 | 30 passed |

说明：Batch 9-I 的证据等级仍为 `L2-fixture-or-dry-run` 加本地 Python 回归测试。它证明 Etsy SEO、情报信号、tech pack、公司调研、Sorftime 类目基线、ML 建模计划、社媒情绪、LLM 技术 source triage、SEO keyword gap 和 SEO 内容 brief 契约可回归，不声明真实 Etsy 排名、真实 SERP、真实 SEO 排名、流量、backlink、发布、平台审核、真实 Sorftime 查询、ASIN 抽样、评论采样、社媒监听、平台导出、生产告警、真实公司报告、live source verification、模型训练、模型表现、部署审批、当前技术研究状态、可制造性、样品通过、合规通过、成本可行或量产准备已经成立。

## 31. Batch 9-J：系统管理与知识工程契约收口

范围：选择剩余 11 个系统管理、知识工程、Skill 治理、物流追踪和供应链 Hub 长尾 Skill。

目标：

- 为每个对象的正式 `tests/cases/{case-slug}/` 补充 `golden-fixture.json`。
- 固定 required output fields、contract rules、failure modes、forbidden claims 和 evidence boundary。
- 在 Python 回归测试中解析 golden fixture，锁定备份/恢复、知识去重、语义分桶、密度热点、Skill 创建、结构修复、质量评估、跨项目管理、优化计划、物流异常和供应链 Hub 路由契约。
- 防止后续把 fixture 输出误写成真实文件恢复、技能安装/发布、自动修复、生产优化、知识库写入、物流预约、FBA appointment change、库存调整、供应商批准、PO 创建或真实外部系统证据。
- 将 `skills/*/tests/cases/*` 的 `golden-fixture.json` 缺口收口为 0。

执行状态：已完成。

Batch 9-J 新增正式索引：

- `docs/workflows/workflow-l3-quality-system-knowledge-batch9j-stable.md`

Batch 9-J 覆盖对象：

- `file-history-manager`
- `kee-knowledge-similarity-analyzer`
- `kee-semantic-bucketer`
- `kee-semantic-density-analyzer`
- `lute-skills-creator`
- `lute-skills-doctor`
- `lute-skills-eval`
- `lute-skills-manage`
- `lute-skills-opt`
- `scm-logistics-tracker`
- `scm-main-hub`

Batch 9-J 定向测试结果：

| 指标 | 数量 |
|---|---:|
| 覆盖 Skill | 11 |
| 新增 `golden-fixture.json` | 11 |
| 新增 case regression 文件 | 5 |
| 定向 Python 回归测试 | 35 passed |
| 剩余 `golden-fixture.json` 缺口 | 0 |

说明：Batch 9-J 的证据等级仍为 `L2-fixture-or-dry-run` 加本地 Python 回归测试。它证明备份/恢复、知识去重、语义分桶、密度热点、Skill 创建、结构修复、质量评估、跨项目管理、优化计划、物流异常和供应链 Hub 路由契约可回归，不声明真实文件恢复、跨会话回滚、技能安装、技能发布、自动修复、自动优化、生产知识库写入、真实物流预约、承运商改约、FBA appointment change、库存调整、供应商操作、PO 创建或 live side effect 已经发生。

## 32. L3+：Golden Fixture Schema 全局门禁

范围：覆盖全部 81 个正式 Skill 的 `tests/cases/*/golden-fixture.json`。

目标：

- 新增 `layout/scripts/validate_golden_fixtures.py`，把 golden fixture 完整性从分散 case regression 提升为全局门禁。
- 校验 `skill` 与目录 skill 绑定，`case_slug` 与案例目录绑定。
- 校验 required schema keys、allowed optional keys、rule list、metric formula、forbidden claim wording 和 evidence boundary。
- 强制 `evidence_grade` 保持为 `L2-fixture-or-dry-run`，防止 fixture 输出被误晋升为生产只读证据、授权 live 证据或客户证据。
- 在 `tests/layout/test_layout_scripts.py` 中补充 validator 单测，覆盖正常 fixture、缺失 fixture、invalid JSON 和 schema drift。

执行状态：已完成。

L3+ 新增正式索引：

- `docs/workflows/workflow-l3-golden-fixture-schema-validator-stable.md`

L3+ 当前基线：

| 指标 | 数量 |
|---|---:|
| Total skills | 81 |
| Case directories | 81 |
| Golden fixtures | 81 |
| Valid fixtures | 81 |
| Schema issues | 0 |
| Strict gate status | pass |
| layout 单测 | 37 passed |

说明：该门禁仍是 `L2-fixture-or-dry-run` 证据。它证明本地 fixture schema 与证据边界合规，不声明生产只读探测、外部平台读取、真实客户证据、真实审批授权或 live side effect 已经发生。

## 33. L3+：生产只读证据采集预案

范围：覆盖全部 81 个正式 Skill 的生产只读证据分类地图。

目标：

- 新增 `layout/scripts/plan_production_readonly_evidence.py`，只做 plan-only 分类，不连接外部系统。
- 将每个 Skill 归入 `l3_candidate_readonly`、`l2_fixture_only` 或 `l4_requires_authorization`。
- 显式输出 `network_access_required=False`、`external_system_read_performed=False`、`live_side_effect_performed=False`。
- 为 L3 候选 Skill 标出只读证据来源和晋升条件。
- 为 L4 风险 Skill 标出授权阻断项，避免发送、发布、改价、订舱、库存、供应商、恢复、审批或写入动作混入 L3。
- 在 `tests/layout/test_layout_scripts.py` 中补充 plan-only 单测，覆盖三类分类、无 side effect、缺失 fixture context 阻断和 Markdown frontmatter。

执行状态：已完成。

L3+ 新增正式索引：

- `docs/workflows/workflow-l3-production-readonly-evidence-plan-stable.md`

L3+ 当前分类基线：

| 分类 | 数量 |
|---|---:|
| `l3_candidate_readonly` | 56 |
| `l2_fixture_only` | 11 |
| `l4_requires_authorization` | 14 |

L3+ 当前验证结果：

| 指标 | 数量 |
|---|---:|
| Total skills | 81 |
| Classified skills | 81 |
| Blocking issues | 0 |
| Strict gate status | pass |
| layout 单测 | 41 passed |

说明：该预案仍是 `L2-fixture-or-dry-run` 证据。它证明本地规划完整、分类明确、side effect 边界关闭，不声明生产只读探测、外部平台读取、真实客户证据、真实审批授权或 live side effect 已经发生。

## 34. L3+：只读证据采集清单 Batch 1

范围：从 56 个 `l3_candidate_readonly` 中选择低风险本地资产批次。

目标：

- 新增 `layout/scripts/plan_l3_readonly_evidence_collection.py`，生成 batch1 只读证据采集清单。
- 默认只选择不依赖用户平台导出、且属于知识工程/Skill 治理前缀的本地对象。
- 为每个对象列出 required source paths、optional source paths、minimum evidence fields、required checks 和 prohibited actions。
- 明确输出 `collection_mode=plan-only`、`network_access_required=False`、`external_system_read_performed=False`、`live_side_effect_performed=False`。
- 修正 `plan_production_readonly_evidence.py` 的 marker 匹配规则，避免 `bi` 子串误判为 BI 只读快照来源。
- 在 `tests/layout/test_layout_scripts.py` 中补充采集清单单测和 marker 词边界回归测试。

执行状态：已完成。

L3+ 新增正式索引：

- `docs/workflows/workflow-l3-readonly-evidence-collection-batch1-stable.md`

Batch 1 覆盖对象：

- `kee-semantic-bucketer`
- `kee-semantic-density-analyzer`
- `lute-skills-eval`
- `kee-mece-knowledge-extractor`
- `kee-semantic-document-chunker`
- `lute-skills-creator`
- `lute-skills-doctor`
- `kee-knowledge-similarity-analyzer`

L3+ 当前验证结果：

| 指标 | 数量 |
|---|---:|
| Source L3 candidates | 56 |
| Local low-risk candidates | 8 |
| Selected skills | 8 |
| Blocking issues | 0 |
| Strict gate status | pass |
| layout 单测 | 45 passed |

说明：该清单仍是 `L2-fixture-or-dry-run` 证据。它证明采集计划完整、来源限定为本地仓库资产、side effect 边界关闭，不声明本地证据包已经生成，也不声明任何 Skill 已晋升为 `L3-production-read-only`。

## 35. L3+：本地只读证据包 Batch 1

范围：执行 Batch 1 清单中的 8 个本地知识工程/Skill 治理对象，只读取 repository-local artifacts。

目标：

- 新增 `layout/scripts/collect_l3_readonly_evidence_package.py`，根据 Batch 1 清单生成本地只读证据包。
- 读取本地文件并记录 `source_path`、`evidence_type`、`collected_at`、`collector`、`repository_commit`、`sha256`、`size_bytes`、`side_effect_confirmed_false` 和 `evidence_grade_label`。
- 生成 machine-readable JSON 证据包与正式 Markdown 摘要。
- 保持 `network_access_required=False`、`external_system_read_performed=False`、`live_side_effect_performed=False`。
- 证据包只保存 manifest，不嵌入源文件正文，降低敏感信息扩散风险。
- 在 `tests/layout/test_layout_scripts.py` 中补充证据包生成、source plan 阻断传递和 Markdown frontmatter 测试。

执行状态：已完成。

L3+ 新增正式索引：

- `docs/workflows/workflow-l3-readonly-evidence-package-batch1-stable.md`
- `docs/workflows/workflow-l3-readonly-evidence-package-batch1-data-stable.json`

Batch 1 证据包覆盖对象：

- `kee-semantic-bucketer`
- `kee-semantic-density-analyzer`
- `lute-skills-eval`
- `kee-mece-knowledge-extractor`
- `kee-semantic-document-chunker`
- `lute-skills-creator`
- `lute-skills-doctor`
- `kee-knowledge-similarity-analyzer`

L3+ 当前证据包结果：

| 指标 | 数量 |
|---|---:|
| Selected skills | 8 |
| Artifact count | 115 |
| Required artifacts | 32 |
| Optional artifacts | 83 |
| Blocking issues | 0 |
| Strict gate status | pass |
| layout 单测 | 48 passed |

说明：该证据包的证据等级为 `L3-production-read-only`，但范围严格限定为 `repository-local artifacts only`。它证明本地仓库 artifact 在记录的 commit 下可读且 checksum 可复核，不声明外部生产系统、客户数据、平台账号、审批授权或 live side effect 已经发生。

## 36. L3+：本地只读证据包校验门禁

范围：校验 Batch 1 本地只读证据包的 schema、checksum、size、artifact existence、manifest-only 策略、side-effect 边界和 Markdown frontmatter。

目标：

- 新增 `layout/scripts/validate_l3_readonly_evidence_package.py`，读取正式 JSON 证据包和本地 artifact 进行可重复校验。
- 校验 top-level package schema、skill package schema、artifact manifest schema 和禁止嵌入源文件正文的内容策略。
- 校验 `network_access_required=False`、`external_system_read_performed=False`、`live_side_effect_performed=False`，并逐项校验 `side_effect_confirmed_false=True`。
- 对每个 artifact 复核 repository-relative path、存在性、`sha256`、`size_bytes` 和 `evidence_type`。
- 校验正式 Markdown 摘要具备项目要求的 frontmatter。
- 在 `tests/layout/test_layout_scripts.py` 中补充 validator 通过路径、checksum 漂移、content/side-effect 违规和 Markdown frontmatter 测试。

执行状态：已完成。

L3+ 新增正式索引：

- `docs/workflows/workflow-l3-readonly-evidence-package-validator-stable.md`

L3+ 当前校验结果：

| 指标 | 数量 |
|---|---:|
| Selected skills | 8 |
| Artifact count | 115 |
| Checked artifacts | 115 |
| Required artifacts | 32 |
| Optional artifacts | 83 |
| Schema issues | 0 |
| Checksum issues | 0 |
| Missing artifacts | 0 |
| Side effect issues | 0 |
| Content policy issues | 0 |
| Strict gate status | pass |
| layout 单测 | 52 passed |

说明：该门禁只验证 repository-local evidence package 是否仍可复核，不提升证据等级边界。它不声明外部生产系统、客户数据、平台账号、审批授权或 live side effect 已经发生。

## 37. L3+：只读证据采集清单 Batch 2

范围：扩展非 `kee-/lute-skills-` 的 repository-local 候选选择策略，只生成采集清单，不生成证据包。

目标：

- 扩展 `layout/scripts/plan_l3_readonly_evidence_collection.py`，支持 `--batch-id local-assets-batch1|local-assets-batch2`。
- 保持 Batch 1 默认行为不变，继续覆盖 `kee-/lute-skills-` 本地治理对象。
- 新增 Batch 2 策略：只选择 `l3_candidate_readonly`、无 `user_provided*` 来源、非 `kee-/lute-skills-` 前缀的对象。
- Batch 2 按 live-action 风险、skill-family priority 和 skill name 排序。
- 保持 `collection_mode=plan-only`、`network_access_required=False`、`external_system_read_performed=False`、`live_side_effect_performed=False`。
- 允许 Batch 2 小批次通过。当前严格边界下只有 2 个合格对象，不因凑满 8 个而放宽到用户提供的平台导出、生产账号、客户数据或外部系统读取。
- 在 `tests/layout/test_layout_scripts.py` 中补充 Batch 2 选择策略、排除规则和 Markdown frontmatter 测试。

执行状态：已完成。

L3+ 新增正式索引：

- `docs/workflows/workflow-l3-readonly-evidence-collection-batch2-stable.md`

Batch 2 覆盖对象：

- `bm-brand-voice-extractor`
- `cbec-category-sourcing-report`

L3+ 当前验证结果：

| 指标 | 数量 |
|---|---:|
| Source L3 candidates | 56 |
| Eligible candidates | 2 |
| Excluded user-provided candidates | 43 |
| Excluded prefix candidates | 11 |
| Selected skills | 2 |
| Blocking issues | 0 |
| Strict gate status | pass |
| layout 单测 | 54 passed |

说明：该清单仍是 `L2-fixture-or-dry-run` 证据。它只证明 Batch 2 的本地只读采集计划完整、选择边界可复核、side effect 边界关闭；不声明 Batch 2 证据包已经生成，也不声明任何对象已经晋升为 `L3-production-read-only`。

## 38. L3+：本地只读证据包 Batch 2

范围：执行 Batch 2 清单中的 2 个非 `kee-/lute-skills-` 本地只读候选，只读取 repository-local artifacts。

目标：

- 扩展 `layout/scripts/collect_l3_readonly_evidence_package.py`，支持 `--batch-id local-assets-batch1|local-assets-batch2`。
- 保持 Batch 1 默认证据包生成行为不变。
- 生成 Batch 2 machine-readable JSON 证据包与正式 Markdown 摘要。
- 记录 `source_path`、`evidence_type`、`repository_commit`、`sha256`、`size_bytes`、`source_scope`、`side_effect_confirmed_false` 和 `evidence_grade_label`。
- 保持 `network_access_required=False`、`external_system_read_performed=False`、`live_side_effect_performed=False`。
- 使用 `validate_l3_readonly_evidence_package.py --package ... --package-md ... --strict` 对 Batch 2 自定义路径进行校验。
- 在 `tests/layout/test_layout_scripts.py` 中补充 Batch 2 证据包生成和 Markdown frontmatter 测试。

执行状态：已完成。

L3+ 新增正式索引：

- `docs/workflows/workflow-l3-readonly-evidence-package-batch2-stable.md`
- `docs/workflows/workflow-l3-readonly-evidence-package-batch2-data-stable.json`

Batch 2 证据包覆盖对象：

- `bm-brand-voice-extractor`
- `cbec-category-sourcing-report`

L3+ 当前证据包结果：

| 指标 | 数量 |
|---|---:|
| Selected skills | 2 |
| Artifact count | 20 |
| Checked artifacts | 20 |
| Required artifacts | 8 |
| Optional artifacts | 12 |
| Schema issues | 0 |
| Checksum issues | 0 |
| Missing artifacts | 0 |
| Side effect issues | 0 |
| Content policy issues | 0 |
| Strict gate status | pass |
| layout 单测 | 56 passed |

说明：该证据包的证据等级为 `L3-production-read-only`，但范围严格限定为 `repository-local artifacts only`。它证明 Batch 2 本地仓库 artifact 在记录的 commit 下可读且 checksum 可复核，不声明外部生产系统、客户数据、平台账号、审批授权或 live side effect 已经发生。

## 39. L3+：本地只读证据包 Registry

范围：集中登记 Batch 1/2 本地只读证据包，统一记录 JSON、Markdown、validator 命令、checksum、artifact 计数和证据边界。

目标：

- 新增 `layout/scripts/build_l3_readonly_evidence_registry.py`，扫描 `docs/workflows/workflow-l3-readonly-evidence-package-batch*-data-stable.json`。
- 对每个 evidence package 调用 `validate_l3_readonly_evidence_package.py` 进行校验，不依赖手写登记。
- 生成 registry JSON 与正式 Markdown 摘要。
- registry 只记录 package manifest、package checksum、validator 命令、计数和 skill 名称，不嵌入源文件正文。
- 保持 `network_access_required=False`、`external_system_read_performed=False`、`live_side_effect_performed=False`。
- 在 `tests/layout/test_layout_scripts.py` 中补充 registry 通过路径、package drift fail-closed 和 Markdown frontmatter 测试。

执行状态：已完成。

L3+ 新增正式索引：

- `docs/workflows/workflow-l3-readonly-evidence-package-registry-stable.md`
- `docs/workflows/workflow-l3-readonly-evidence-package-registry-data-stable.json`

Registry 当前结果：

| 指标 | 数量 |
|---|---:|
| Package count | 2 |
| Total selected skills | 10 |
| Total artifacts | 135 |
| Total checked artifacts | 135 |
| Total required artifacts | 40 |
| Total optional artifacts | 95 |
| Package validation issues | 0 |
| Blocking issues | 0 |
| Strict gate status | pass |
| layout 单测 | 59 passed |

说明：该 registry 的证据等级仍严格限定为 `L3-production-read-only` / `repository-local artifacts only`。它只证明 Batch 1/2 evidence package 资产登记完整且逐包 validator 可复核，不声明外部生产系统、客户数据、平台账号、审批授权或 live side effect 已经发生。

当前工作树注意事项：

- 当前工作树应继续按原子提交拆分：归档/CI 治理、Skill 案例资产、产品代码分别提交。
- L3 覆盖扩容、golden fixture 缺口收口、schema 全局门禁、生产只读证据预案、Batch 1 采集清单、本地只读证据包、证据包校验门禁、Batch 2 采集清单、Batch 2 本地只读证据包与 evidence package registry 已完成。后续治理应定义 Batch 3 候选池策略，或为授权 live side effect 单独建账。

## 40. L3+：Batch 3 用户提供只读导出候选池策略

范围：在 Batch 1/2 repository-local 证据包完成并登记后，定义剩余 L3 候选的 Batch 3 策略。该批次不生成 L3 证据包，只建立用户提供脱敏只读导出的候选池、验收字段、脱敏要求和禁止动作。

目标：

- 新增 `layout/scripts/plan_l3_batch3_candidate_strategy.py`，读取 `plan_production_readonly_evidence.py` 与 `build_l3_readonly_evidence_registry.py` 的结果。
- 自动扣除 Batch 1/2 已登记覆盖对象，识别剩余 L3 候选。
- 强制 Batch 3 只进入 `candidate-pool-only` 策略状态，不读取外部系统、不连接平台账号、不接收未脱敏客户数据、不执行 live side effect。
- 对每个候选记录 `user_provided_sources`、`redaction_profile`、`required_export_manifest_fields`、`prohibited_actions` 和 `forbidden_claims`。
- 当 registry 缺失或仍存在 pure repository-local 候选时 fail closed，防止绕过本地证据链条直接进入用户数据治理。
- 在 `tests/layout/test_layout_scripts.py` 中补充 Batch 3 策略通过路径、缺 registry fail-closed 和 Markdown frontmatter 测试。

执行状态：已完成。

L3+ 新增正式索引：

- `docs/workflows/workflow-l3-batch3-candidate-strategy-stable.md`
- `docs/workflows/workflow-l3-batch3-candidate-strategy-data-stable.json`

Batch 3 推荐首批候选：

- `cbec-customer-voice-analyzer`
- `mkt-competitor-alternatives`
- `seo-competitor-analyzer`
- `cbec-product-attribute-analyzer`
- `gtm-icp-profiler`
- `pp-jtbd-analyzer`
- `seo-technical-audit`
- `da-social-sentiment-tracker`

L3+ 当前策略结果：

| 指标 | 数量 |
|---|---:|
| Registry package count | 2 |
| Covered skills | 10 |
| Source L3 candidates | 56 |
| Remaining L3 candidates | 46 |
| Pure repository-local remaining | 0 |
| User-provided candidates | 46 |
| Recommended candidate count | 8 |
| Blocking issues | 0 |
| Strict gate status | pass |
| layout 单测 | 62 passed |

说明：Batch 3 当前仍是 `L2-fixture-or-dry-run` / `candidate-pool-only` 策略资产。它证明剩余 L3 候选的用户提供只读导出治理边界已经可复核，不声明任何用户导出已经提交、不声明外部生产系统已读取、不声明客户数据已采集、不声明任何对象已经晋升为 `L3-production-read-only`。

## 41. L3+：Batch 3 用户提供导出 Manifest 门禁与模板

范围：为 Batch 3 候选池补齐用户提供脱敏只读导出的 manifest validator 和示例模板。该步骤仍不读取真实导出文件正文，不连接外部平台，不验证客户数据，只验证 manifest 的结构、安全声明、候选池匹配和禁止动作确认。

目标：

- 新增 `layout/scripts/validate_l3_batch3_user_export_manifest.py`。
- 支持生成 manifest JSON 模板和 Markdown 使用说明。
- 支持 `--allow-template` 模式校验模板形状，但默认严格模式禁止模板占位值冒充真实 manifest。
- 校验 `skill` 必须属于 Batch 3 candidate pool，`source_type` 必须属于该 Skill 允许的 `user_provided_sources`。
- 校验 manifest 不得嵌入 `records`、`rows`、`content`、`raw_text`、`customer_data`、`credentials` 等源数据或敏感内容字段。
- 校验 `network_access_required=False`、`external_system_read_performed=False`、`live_side_effect_performed=False`、`source_file_content_embedded=False` 和 `query_execution_performed_by_script=False`。
- 在 `tests/layout/test_layout_scripts.py` 中补充模板模式通过、模板冒充真实 manifest 阻断、嵌入内容和未知候选阻断、Markdown frontmatter 测试。

执行状态：已完成。

L3+ 新增正式索引：

- `docs/workflows/workflow-l3-batch3-user-export-manifest-template-stable.md`
- `docs/workflows/workflow-l3-batch3-user-export-manifest-template-data-stable.json`
- `docs/workflows/workflow-l3-batch3-user-export-manifest-validator-stable.md`
- `docs/workflows/workflow-l3-batch3-user-export-manifest-validator-data-stable.json`

L3+ 当前门禁结果：

| 指标 | 数量 |
|---|---:|
| Validation mode | template-only |
| Manifest template mode | True |
| Candidate pool match | True |
| Source type allowed for skill | True |
| Source file content read | False |
| Required key issues | 0 |
| Schema issues | 0 |
| Template placeholder issues | 0 |
| Strategy issues | 0 |
| Safety flag issues | 0 |
| Forbidden content issues | 0 |
| Blocking issues | 0 |
| Strict gate status | pass |
| layout 单测 | 66 passed |

说明：该门禁通过只证明模板 manifest 的形状和安全声明可接受。真实用户导出仍必须提交非模板 manifest，并在后续 evidence package 中验证脱敏文件 manifest；不得把模板门禁通过写成真实生产读取、客户授权、客户数据采集或 `L3-production-read-only` 晋升。

## 42. L3+：Batch 3 非模板 Manifest 最小合规夹具

范围：在模板门禁之后，补齐一个非模板 manifest 的最小合规样例，并建立 pass/fail 双路径回归。该样例使用假脱敏文件路径和合法 sha256 字符串，只验证 manifest 结构，不读取导出文件正文，不证明文件存在，不证明真实用户导出已经提交。

目标：

- 扩展 `layout/scripts/validate_l3_batch3_user_export_manifest.py`，新增 `--sample-json` 与 `--sample-md`。
- 新增 `build_sample_manifest()`，生成 `template_manifest=False` 的最小合规样例。
- 样例使用 `tmp/outputs/tmp-user-provided-redacted-platform-export-20260613-01.csv` 作为假脱敏文件路径。
- 样例使用合法 64 位小写 hex sha256 字符串，但 validator 不读取文件正文，也不计算真实文件 checksum。
- 补充 pass 路径测试：最小非模板 sample 通过 strict manifest gate。
- 补充 fail 路径测试：候选 Skill 匹配但 `source_type` 不属于该 Skill 允许来源时触发 `B3MAN011`。
- 补充 sample Markdown frontmatter 测试。

执行状态：已完成。

L3+ 新增正式索引：

- `docs/workflows/workflow-l3-batch3-user-export-manifest-sample-valid-stable.md`
- `docs/workflows/workflow-l3-batch3-user-export-manifest-sample-valid-data-stable.json`
- `docs/workflows/workflow-l3-batch3-user-export-manifest-sample-validator-stable.md`
- `docs/workflows/workflow-l3-batch3-user-export-manifest-sample-validator-data-stable.json`

L3+ 当前 sample 门禁结果：

| 指标 | 数量 |
|---|---:|
| Validation mode | real-manifest |
| Manifest template mode | False |
| Candidate pool match | True |
| Source type allowed for skill | True |
| Source file content read | False |
| Required key issues | 0 |
| Schema issues | 0 |
| Template placeholder issues | 0 |
| Strategy issues | 0 |
| Safety flag issues | 0 |
| Forbidden content issues | 0 |
| Blocking issues | 0 |
| Strict gate status | pass |
| layout 单测 | 69 passed |

说明：该 sample 通过只证明“非模板 manifest 的最小合规形状”能被 validator 接受。它仍是 `L2-fixture-or-dry-run` 级治理夹具，不是用户真实导出，不是生产只读证据，不得声明任何对象已晋升为 `L3-production-read-only`。

## 43. L3+：Batch 3 Manifest 接收前 Preflight SOP

范围：在模板、sample 和 validator 之后，建立真实 manifest 接收前的一页 SOP。该 SOP 只定义用户提交前的命名、放置目录、脱敏声明、禁止字段和审计命令，不接收真实导出文件，不读取导出正文，不计算真实文件 checksum，不证明生产读取或客户授权。

目标：

- 新增 `layout/scripts/build_l3_batch3_manifest_preflight_sop.py`。
- 从 Batch 3 strategy 和 manifest validator 常量生成 SOP，避免手写规则漂移。
- 明确 incoming manifest 和 redacted export 在通过 validator 前只进入 `tmp/outputs/`。
- 明确 validated report 才进入 `docs/workflows/`。
- 固化 incoming manifest 命名公式：`tmp/outputs/tmp-user-provided-manifest-[skill]-[source-type]-[YYYYMMDD]-[nn].json`。
- 固化 incoming redacted export 命名公式：`tmp/outputs/tmp-user-provided-redacted-export-[skill]-[source-type]-[YYYYMMDD]-[nn].[csv|json|parquet]`。
- 固化禁止字段：`records`、`rows`、`content`、`raw_text`、`customer_data`、`credentials`、`token`、`cookie` 等。
- 固化审计命令：manifest strict validator、Batch 3 strategy gate、layout manifest 测试子集。
- 在 `tests/layout/test_layout_scripts.py` 中补充 SOP 通过路径、缺 reference path fail-closed 和 Markdown frontmatter 测试。

执行状态：已完成。

L3+ 新增正式索引：

- `docs/workflows/workflow-l3-batch3-manifest-preflight-sop-stable.md`
- `docs/workflows/workflow-l3-batch3-manifest-preflight-sop-data-stable.json`

L3+ 当前 SOP 门禁结果：

| 指标 | 数量 |
|---|---:|
| Candidate pool count | 46 |
| Incoming manifest directory | `tmp/outputs/` |
| Incoming redacted export directory | `tmp/outputs/` |
| Validated report directory | `docs/workflows/` |
| Source file content read | False |
| Network access required | False |
| External system read performed | False |
| Live side effect performed | False |
| Blocking issues | 0 |
| Strict gate status | pass |
| layout 单测 | 72 passed |

说明：该 SOP 通过只证明“接收前流程、命名、目录和审计命令”已经可复核。它仍是 `L2-fixture-or-dry-run` 级治理资产，不代表用户已提交真实 manifest，不代表导出文件存在，不代表生产只读证据已采集，也不得声明任何对象已晋升为 `L3-production-read-only`。

## 44. L3+：Batch 3 Manifest Intake Dry-run 执行器

范围：在 preflight SOP 之后，建立真实 manifest intake 的 dry-run 执行器。该执行器只扫描 `tmp/outputs/` 中匹配命名的 manifest JSON，并调用 manifest validator 生成 intake report；不移动文件，不归档，不读取导出正文，不计算真实导出 checksum，不提升证据等级。

目标：

- 新增 `layout/scripts/run_l3_batch3_manifest_intake_dry_run.py`。
- 默认扫描 `tmp/outputs/tmp-user-provided-manifest-*.json`。
- 空队列默认允许通过，用于没有真实 incoming manifest 时的接收链路健康检查。
- 支持 `--fail-on-empty`，用于需要强制存在 incoming manifest 的执行场景。
- 对每个 manifest 调用 `validate_l3_batch3_user_export_manifest.py` 的 `build_report()`，只汇总 manifest 级 validator 结果。
- 固定 `source_file_content_read=False`、`file_move_performed=False`、`archive_performed=False`、`evidence_grade_promoted=False`。
- 在 `tests/layout/test_layout_scripts.py` 中补充空队列通过、合法 manifest 通过、错误 source_type manifest 失败、Markdown frontmatter 测试。

执行状态：已完成。

L3+ 新增正式索引：

- `docs/workflows/workflow-l3-batch3-manifest-intake-dry-run-stable.md`
- `docs/workflows/workflow-l3-batch3-manifest-intake-dry-run-data-stable.json`

L3+ 当前 dry-run 结果：

| 指标 | 数量 |
|---|---:|
| Intake mode | dry-run |
| Manifest count | 0 |
| Valid manifests | 0 |
| Failed manifests | 0 |
| Manifest validator issues | 0 |
| Source file content read | False |
| File move performed | False |
| Archive performed | False |
| Evidence grade promoted | False |
| Preflight SOP status | pass |
| Blocking issues | 0 |
| Strict gate status | pass |
| layout 单测 | 76 passed |

说明：该 dry-run 报告通过只证明 intake 执行器、preflight SOP 和 manifest validator 的空队列链路可复核。当前没有真实 incoming manifest，不代表用户已提交文件，不代表导出文件存在，不代表生产只读证据已采集，也不得声明任何对象已晋升为 `L3-production-read-only`。

## 45. L3+：Batch 3 Manifest Evidence Package 预案

范围：在 manifest intake dry-run 之后，建立 repository-local evidence package 的 plan-only 预案。该预案只定义 dry-run 通过后如何进入 evidence package collection；不生成 evidence package，不读取导出正文，不移动 incoming 文件，不归档，不连接外部系统，不证明生产读取或客户授权。

目标：

- 新增 `layout/scripts/plan_l3_batch3_manifest_evidence_package.py`。
- 复用 `run_l3_batch3_manifest_intake_dry_run.py` 的 intake 结果，避免 evidence package 预案绕过 manifest validator。
- 空队列默认允许通过，用于当前无真实 incoming manifest 时的链路健康检查。
- 合法 manifest 只进入 package candidate 预案，不自动生成证据包。
- 无效 manifest 会阻断 package plan，并保留 validator failure code。
- package collection 的后续边界限定为本地已脱敏 artifact 的 checksum、size 和 provenance，不嵌入 source file 内容。
- 固定 `source_file_content_read=False`、`source_file_content_embedded=False`、`file_move_performed=False`、`archive_performed=False`、`package_generation_performed=False`、`evidence_grade_promoted=False`。
- 在 `tests/layout/test_layout_scripts.py` 中补充空队列通过、合法 manifest candidate、无效 manifest 阻断、Markdown frontmatter 测试。

执行状态：已完成。

L3+ 新增正式索引：

- `docs/workflows/workflow-l3-batch3-manifest-evidence-package-plan-stable.md`
- `docs/workflows/workflow-l3-batch3-manifest-evidence-package-plan-data-stable.json`

L3+ 当前 evidence package 预案结果：

| 指标 | 数量 |
|---|---:|
| Plan mode | `plan-only` |
| Intake manifest count | 0 |
| Valid manifests | 0 |
| Failed manifests | 0 |
| Package candidates | 0 |
| Source file content read | False |
| Source file content embedded | False |
| File move performed | False |
| Archive performed | False |
| Package generation performed | False |
| Evidence grade promoted | False |
| Network access required | False |
| External system read performed | False |
| Live side effect performed | False |
| Blocking issues | 0 |
| Strict gate status | pass |
| layout 单测 | 80 passed |

说明：该 evidence package 预案通过只证明“manifest dry-run 后的本地证据包采集计划”可复核。当前没有真实 incoming manifest，没有生成 evidence package，没有读取导出正文，没有访问外部系统，也不得声明任何对象已晋升为 `L3-production-read-only`。

## 46. L3+：Batch 3 Manifest Evidence Package Collector Fixture

范围：在 evidence package 预案之后，建立可执行的 manifest-backed collector fixture。该 collector 读取本地 fixture manifest 和脱敏聚合 CSV 的 bytes，仅用于校验 `source_file_size_bytes` 与 `sha256`；不嵌入 source file 正文，不移动文件，不归档，不连接外部系统，不证明客户授权或真实生产读取。

目标：

- 将 Batch 3 manifest schema 升级到 `2026-06-13.l3-batch3-user-export-manifest.v2`。
- 新增 manifest 必填字段 `source_file_size_bytes`，让 collector 能校验文件大小声明。
- 新增 `layout/scripts/collect_l3_batch3_manifest_evidence_package.py`。
- 新增正式测试 fixture：
  - `tests/fixtures/l3-batch3-manifest-evidence-package/l3-batch3-redacted-export-fixture-20260613-01.csv`
  - `tests/fixtures/l3-batch3-manifest-evidence-package/l3-batch3-redacted-export-manifest-fixture-20260613-01.json`
- collector 先调用 manifest validator，validator 不通过时 fail-closed。
- collector 拒绝 template manifest、缺失 export、size mismatch、checksum mismatch。
- collector 输出 package JSON/Markdown，只记录 metadata、size、sha256 和 provenance，不嵌入正文。
- 在 `tests/layout/test_layout_scripts.py` 中补充 fixture pass、checksum mismatch、size mismatch、missing export、template manifest、Markdown frontmatter 测试。

执行状态：已完成。

L3+ 新增正式索引：

- `docs/workflows/workflow-l3-batch3-manifest-evidence-package-collector-stable.md`
- `docs/workflows/workflow-l3-batch3-manifest-evidence-package-collector-data-stable.json`

L3+ 同步更新索引：

- `docs/workflows/workflow-l3-batch3-candidate-strategy-stable.md`
- `docs/workflows/workflow-l3-batch3-candidate-strategy-data-stable.json`
- `docs/workflows/workflow-l3-batch3-user-export-manifest-template-stable.md`
- `docs/workflows/workflow-l3-batch3-user-export-manifest-template-data-stable.json`
- `docs/workflows/workflow-l3-batch3-user-export-manifest-validator-data-stable.json`
- `docs/workflows/workflow-l3-batch3-user-export-manifest-sample-valid-data-stable.json`
- `docs/workflows/workflow-l3-batch3-user-export-manifest-sample-validator-data-stable.json`
- `docs/workflows/workflow-l3-batch3-manifest-preflight-sop-stable.md`
- `docs/workflows/workflow-l3-batch3-manifest-preflight-sop-data-stable.json`

L3+ 当前 collector fixture 结果：

| 指标 | 数量 |
|---|---:|
| Collection mode | `fixture-dry-run` |
| Fixture mode | True |
| Evidence grade | `L2-fixture-or-dry-run` |
| Manifest validator status | pass |
| Source file size declared | 138 |
| Source file size observed | 138 |
| Source file bytes read for checksum | True |
| Source file content embedded | False |
| File move performed | False |
| Archive performed | False |
| Network access required | False |
| External system read performed | False |
| Live side effect performed | False |
| Artifact count | 2 |
| Blocking issues | 0 |
| Strict gate status | pass |
| Batch 3 manifest/evidence package 专项测试 | 17 passed |
| layout 单测 | 86 passed |

说明：该 collector fixture 通过只证明“collector 能对本地 fixture manifest + 脱敏聚合 fixture 文件执行 size/sha256 校验”。它不是用户真实导出，不是生产只读证据，不代表用户已授权，不得声明任何对象已晋升为 `L3-production-read-only`。真实 L3 仍需用户提供非 fixture 的脱敏 export 和 manifest，并显式授权执行本地 package collection。
