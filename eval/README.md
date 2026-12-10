# Routing Bench（路由基准）

衡量「用户自然语言查询 → 正确 skill」的可路由性。规范见 `docs/workflows/skill-lifecycle-workflow.md` §4.3，方案见 `docs/adr/ADR-0003-skill-lifecycle-full-program.md` M3-L1。

## 文件

| 文件 | 作用 |
|---|---|
| `routing-bench.json` | 合并后的基准集（生成物，勿手改）：当前 249 skill / 1,313 例；每个 skill 至少 3 正例 + 2 hard-negative |
| `routing-bench-parts/part-*.json` | 分片源文件：新增用例改这里，再跑 merge |
| `runs/<ts>-<tier>.json` | 每次跑分的完整读数（落盘进仓，可 diff） |

## 用法

```bash
# 合并分片 → routing-bench.json（校验：skill 全覆盖、belongs_to 合法、无冲突断言）
python3 scripts/build_routing_bench.py

# 跑分（lexical 离线词法；llm 需 OPENAI_API_KEY）
python3 scripts/route_bench.py --tier lexical
python3 scripts/route_bench.py --tier llm --limit 50   # 冒烟
python3 scripts/route_bench.py --tier both

# 改动 skill 路由字段后的门禁：只跑受影响 skill 的用例 + 与上次 diff
python3 scripts/route_bench.py --tier lexical --changed --diff --gate
```

- `--diff`：与最近一次同 tier run 对比，输出 FIXED / REGRESS / still_missing。
- `--gate`：出现 REGRESS 或 hit@1 低于基线 → exit 1。
- `--changed`：按 `git status skills/` 圈定受影响 skill 的用例子集。

## Expert-Scoped BM25 口径（2026-12-07）

`lexical` 主读数使用生产一致的 `expert_scoped_filter` 口径：每个用例先按目标 Skill 的直接专家归位确定 `expert_id`；无直接专家的通用方法按子场景、再按场景继承确定性专家上下文。该口径测量“已进入正确业务专家上下文后，候选 Skill 能否被正确重排”，不声称专家选择问题已经自动解决。

每次 run 同时输出 `raw_global` 读数。`raw_global` 不带 `expert_id`，用于防止专家作用域掩盖全局检索退化。门禁仍以 top-level lexical `hit@1`、`hit@3` 与逐用例 REGRESS 为准。

## 本地 LLM 执行路由（2026-12-11）

checklist / xpert 评测经本地 claude CLI 执行。已知可用配置：`--model vod/gpt-6-astra[1m]` + `--settings` 注入 `ANTHROPIC_BASE_URL=http://127.0.0.1:3425`（直连本地模型代理）。两个坑：默认 `deepseek/*` 上游余额不足会报 402；`billion-context` 链式代理在大输入下挂起。runner 参考 `scripts/run_checklist_eval_claude.py`。

## 任务级评测试点（2026-12-06）

首批 s2 家族「舆情与危机沟通工作流」三臂任务级评测已完成：4 个 tid × 3 臂 × 独立 judge。试点报告见 `eval/reports/2026-12-06-public-opinion-crisis-task-pilot.md`；聚合读数见 `eval/runs/20261206T1835Z-task-pilot-summary.json`。

errata-adjusted 复测已完成：2 个 adjusted tid × 3 臂 × v2 contract。复测报告见 `eval/reports/2026-12-06-errata-adjusted-retest.md`；聚合读数见 `eval/runs/20261206T0821Z-adjusted-summary.json`；ledger 静态 screen 见 `eval/runs/20261206T0821Z-adjusted-decision-gap-static-audit.json`。

无污染 checklist 四场景验证已完成。结果报告见 `eval/reports/2026-12-06-uncontaminated-validation-results.md`；结论是两张 checklist 继续 incubating，不晋升。

approval checklist 已修至 0.1.2；v2 A+B 已完成 solver 和正式 judge。结果见 `eval/reports/2026-12-06-uncontaminated-validation-v2-results.md`；三个场景均为 ceiling case，但 structured-output retry 使成本超过 6.68 USD 上限。

后续复跑约束：

- `eval/tasks/public-opinion-crisis/consistency-errata-v1.yaml` 是 rubric ↔ 附件一致性 errata overlay；不得回填首轮成绩。
- `eval/tasks/public-opinion-crisis/required-output-fields-v1.yaml` 是 v1+ 必报字段 overlay；只列字段名，不泄露正确值。
- `eval/tasks/public-opinion-crisis/required-output-fields-errata-adjusted-v1.yaml` 是 errata-adjusted v2 必报字段 overlay；附件缺失的精确 KPI、时限或事实必须标为待补证。
- v0/v1 输入包保持原口径；v1/v2 输入包必须用独立 `--batch-id` 生成，不得覆盖旧输入包。
- v1：长度约束 + 必报字段。
- v2：v1 + 结构化 `decision_gap_ledger`。
- `eval/tasks/public-opinion-crisis/errata-adjustments-v1.yaml` 是 errata-adjusted rubric overlay；只修不可复算或与附件冲突的判据。
- `eval/tasks/public-opinion-crisis/errata-adjusted/` 是生成物目录；不要手改，跑 builder 更新。

```bash
# 生成或校验 errata-adjusted 题目包
python3 scripts/build_errata_adjusted_tasks.py
python3 scripts/build_errata_adjusted_tasks.py --check

# 生成 v2 输入包（示例）
python3 scripts/prepare_task_eval_inputs.py \
  --cohort eval/tasks/public-opinion-crisis \
  --batch-id pilot-v2-$(date -u +%Y%m%dT%H%M%SZ) \
  --contract-version v2 \
  --candidate-skills-overlay eval/tasks/public-opinion-crisis/candidate-checklist-v1.yaml

# 生成 errata-adjusted v2 输入包（不执行 solver）
python3 scripts/prepare_task_eval_inputs.py \
  --cohort eval/tasks/public-opinion-crisis/errata-adjusted \
  --batch-id errata-adjusted-v2-$(date -u +%Y%m%dT%H%M%SZ) \
  --contract-version v2 \
  --required-fields-overlay eval/tasks/public-opinion-crisis/required-output-fields-errata-adjusted-v1.yaml \
  --candidate-skills-overlay eval/tasks/public-opinion-crisis/candidate-checklist-v1.yaml

# 单 tid solver；单臂完成即落盘，失败后可 --resume
python3 scripts/run_task_eval_claude.py solve \
  --batch-id <batch> --tid <tid> \
  --base-url http://127.0.0.1:3425 --effort medium --resume

# decision-gap ledger 零成本静态 screen；不替代语义审计
python3 scripts/audit_decision_gap_ledger.py \
  --pattern 'eval/runs/<run-prefix>-*-task-*.json' \
  --audit-config eval/tasks/public-opinion-crisis/decision-gap-ledger-audit-v1.yaml \
  --output eval/runs/<ts>-decision-gap-static-audit.json

# decision-gap ledger judge-only 语义审计；不重跑 solver
python3 scripts/run_decision_gap_semantic_audit.py \
  --pattern 'eval/runs/<run-prefix>-*-task-*.json' \
  --run-id <ts>-decision-gap-semantic \
  --base-url http://127.0.0.1:3425 --effort medium

# cache 隔离成本测量：顺序执行，防止跨臂共享 prompt cache
python3 scripts/run_task_eval_claude.py solve \
  --batch-id <batch> --tid <tid> --run-id <ts>-costcal \
  --parallel 1 --cache-isolated \
  --base-url http://127.0.0.1:3425 --effort medium
```

## 基线（2026-12-05 首跑）

`lexical: n=408 hit@1=70.6% hit@3=79.9% hit@5=82.3% mrr=0.760 avoid_leak=7.8%`

基线即现状地板：此后任何 description/triggers/when_not_to_use/business_scenarios 改动只允许不退化。待基线稳定后再设 Sanbao 式 ≥95% 严格命中线。

## M4 description 试点读数（2026-12-05，同日迭代）

首跑后按 miss/regress 逐轮修 description 与边界声明（约 40 个 SKILL.md frontmatter 改动 + `route_bench.py` 计分器中文词项/三元组加权改进），最新 run `20261205T154300Z`：

`lexical: n=408 hit@1=94.8% hit@3=98.5% hit@5=99.0% mrr=0.968 avoid_leak=6.9%`

- vs 首跑基线：**REGRESS=0**（408 例中原命中全部保持），still_missing 60→21。
- 试点结论：词法层瓶颈主要是「中文触发词缺失」与「边界句被当吸引项」两类；`不适用：`/`边界：`/`→` 标记的句子会进入负项集合（attract 优先，负项中被正项覆盖的词不生效）。
- 残留 21 例多为 rank-2 近miss的真歧义（cbec 母婴私有 vs so- 通用、kee 分块三件套、cbec/pp/da 研究族），属 description 层难再分，需 LLM 抽检或语义层路由解决。

## 已知高混淆区（基准生成时子代理标注，供 M4 description 优化参考）

按混淆风险排序，均为 frontmatter 路由字段层面的真实歧义：

1. **cbec-amazon-listing-expert ↔ so-amazon-listing-optimizer**：触发词几乎一致；cbec 实为 Momcozy 母婴品牌私有语境，so- 为通用版——非母婴查询两边都命中。
2. **价格监控三件套**：ecom-platform-price-monitor ↔ so-ecommerce-price-monitor ↔ so-amazon-competitor-monitor，description 近义。
3. **选品/可行性三角**：cbec-market-insight-selector ↔ cbec-market-viability-auditor ↔ cbec-category-sourcing-report ↔ cbec-product-data-analyzer ↔ pp-product-research-matrix ↔ cross-border-product-selection（后者名不副实，实为 SKU 页面数据提取）。
4. **VOC 四层**：voc-single-post-intelligence-mining（单帖）↔ cbec-customer-voice-analyzer（跨平台）↔ da-voc-sentiment-analyzer（批量情感）↔ da-social-sentiment-tracker（长期监控）。
5. **GTM/MKT 缠绕**：gtm-gtm-strategy-planner ↔ mkt-launch-strategy；gtm-outreach-automation ↔ mkt-cold-email ↔ mkt-email-sequence；mkt-paid-ads ↔ so-amazon-ppc-analyzer（Amazon Ads 两边都沾）。
6. **kee-* 七件套**：chunker↔anchor-splitter（都做切分，靠「锚点是否用户显式给出」区分但 description 未写清）；analyzer↔bucketer↔taxonomy-normalizer（都涉相似/分组）；mece-extractor↔com-knowledge-extractor（都叫知识提取）。
7. **lute-* 管线三件套**：eval↔opt↔doctor（「检查/修复 skill 问题」字面高度重叠）；manage↔doctor（都含「批量」）。
8. **hub 型吸量**：ecom-main-hub / mkt-main-hub / scm-main-hub / seo-main-hub 自述「单一明确需求不要路由到我」，但 description 仍吸走部分单点查询。
9. **语言不一致**：scm-logistics-tracker、company-research 等 description 为纯英文，在中文查询为主的语料里召回偏弱。
10. **文档笔误**：so-amazon-competitor-monitor 的「相关 Skills」把 so-ecommerce-price-monitor 标为「物流成本对比」（应为价格监控）；ecom-main-hub 称编排 5 个子 skill 实列 4 个；pp-jtbd-analyzer 的 When Not to Use 引用了不在库的 `claude-ecom`。
