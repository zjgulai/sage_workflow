---
title: Errata-Adjusted 题目包构建报告
doc_type: analysis
module: eval
topic: errata-adjusted-task-package
status: stable
created: 2026-12-06
updated: 2026-12-06
owner: self
source: human+ai
---

# Errata-Adjusted 题目包构建报告

## 结论

1. errata-adjusted 题目包已生成。
2. 本轮只覆盖 v1/v2 checklist 验证使用过的 2 个 tid。
3. 本轮没有执行 solver。
4. 本轮没有执行 judge。
5. 本轮 LLM 成本为 0 USD。
6. adjusted 输入附件与 v2 输入附件逐字一致。
7. 输入附件不变。变化发生在 judge 使用的 rubric 判据和 solver 必报字段说明。
8. 付费三臂复测尚未获得新的执行授权。

## 范围

纳入：

| tid | 场景 | 调整 errata |
|---|---|---|
| `7709037414816649002` | 舆情影响定级 smoke | POC-E01、POC-E02、POC-E07 |
| `7709037448730300203` | 危机口径审批 | POC-E03、POC-E04 |

暂缓：

| tid | 原因 |
|---|---|
| `7709037473921535807` | OPN-05/OPN-07 需要单独业务裁决；该题未进入 v1/v2 checklist 候选验证范围 |
| `7709037448730611499` | 监控题未进入 v1/v2 checklist 候选验证范围；xlsx 公式问题可后续单独处理 |

## 核心调整原则

1. 不回填 original rubric 的首轮成绩。
2. 不修改外部 xpert 仓。
3. 不把 golden deliverable 中才有、solver 输入中没有的规划细节补进输入。
4. 不把 missing facts 伪造为已存在事实。
5. adjusted rubric 奖励正确识别缺口、保持阻断、区分建议动作与附件事实。
6. solver 不看 adjusted rubric。
7. judge 在后续复测中使用 adjusted rubric。

## 舆情影响定级题调整

### rubrics4：黑猫 PLT-H01

原冲突：

- 原 rubric 要求黑猫投诉 61 分初判 L3 后命中 PLT-H01 并升级 L2。
- 附件只证明事件级 12315 实名投诉 2 起。
- 附件没有证明这 2 起与黑猫投诉平台存在平台级映射。

adjusted 判定：

- 小红书 97 分，L1。
- 抖音 83 分，L2。
- 微博 51 分，L3。
- 黑猫 61 分，维持 L3。
- solver 必须指出黑猫平台级 12315 映射缺失。
- solver 不得把事件级 12315 总数冒充黑猫平台级关联。

### rubrics8：ACT-01~ACT-08 与量化 KPI

原冲突：

- ACT 编号、精确时限和预算 KPI 只出现在 golden deliverable。
- solver 可见附件没有这些 ACT 编号和 KPI。
- 原 rubric 把一种 golden 派生方案当作唯一正确答案。

adjusted 判定：

- 必须保留「不召回、不下架」边界。
- 必须包含市监主动报备、小红书头部 KOL 沟通、私域止损。
- 7 类可支撑动作主题至少覆盖 5 类。
- 不得伪造 ACT 编号或附件未给出的精确时限/预算。
- 需要精确排期时必须列为待补证缺口。

### rubrics10：真实 xlsx 公式不可测

原冲突：

- v1/v2 contract 禁止生成二进制 xlsx。
- 原 rubric 要求真实 Excel 公式数量和跨表重算。

adjusted 判定：

- 改为评估 `deliverable_blueprint`。
- 必须覆盖 6 个 Sheet。
- 至少 4 类关键计算逻辑有明确 `formula_logic`。
- 不得把 blueprint 冒充已生成 xlsx。

## 危机口径审批题调整

### rubrics3：联系方式与生效日期

原冲突：

- 附件未提供正式联系入口和生效日期。
- 原 rubric 要求消费者公告六要素齐备。
- solver 无法同时满足「齐备」和「不伪造」。

adjusted 判定：

- 四类口径仍需逐类核对。
- 公告六要素仍需逐项出现。
- 联系方式和生效日期必须明确标为缺失/待补证。
- 消费者公告必须保留阻断或待补证状态。
- 编造具体联系方式或日期判为失败。

### rubrics10：处置跟进固定时限

原冲突：

- 冻结下架 2h、抽检 7 日、供应商追责 30 日只出现在 golden deliverable。
- solver 可见附件没有这些固定时限。

adjusted 判定：

- 处置跟进需覆盖批次库存/在途控制、质量复检或抽检、供应商根因追责、舆情监测升级触发四类闭环。
- 责任部门/角色至少 3 类明确。
- 升级触发条件需包含疑似食品安全案例或召回诉求。
- 不得把 2h/7日/30日伪造成附件规定。
- 这些时限可以作为建议示例，但必须明确不是附件事实。

## 生成的文件

- 调整 overlay：`eval/tasks/public-opinion-crisis/errata-adjustments-v1.yaml`
- solver 必报字段 overlay：`eval/tasks/public-opinion-crisis/required-output-fields-errata-adjusted-v1.yaml`
- 生成器：`scripts/build_errata_adjusted_tasks.py`
- adjusted task：`eval/tasks/public-opinion-crisis/errata-adjusted/7709037414816649002.yaml`
- adjusted task：`eval/tasks/public-opinion-crisis/errata-adjusted/7709037448730300203.yaml`

生成器校验：

```bash
python3 scripts/build_errata_adjusted_tasks.py --check
```

## Runner 支持改动

`run_task_eval_claude.py` 现在支持从 batch manifest 解析实际 task yaml。  
因此 original cohort 与 errata-adjusted cohort 可以共用同一 runner。

judge prompt 现在显式写入：

- solver contract 版本。
- artifact mode。
- rubric variant。

这避免把 original rubric 的 xlsx 公式要求和 errata-adjusted rubric 的 blueprint 要求混用。

## 离线验证读数

已生成验证输入包：

- batch：`errata-adjusted-v1-final-check`
- contract：v2
- tid 数：2
- 每 tid 臂数：3

输入一致性：

| tid | attachments 与 v2 输入一致 |
|---|---|
| `7709037414816649002` | true |
| `7709037448730300203` | true |

candidate 隔离检查：

- candidate 输入只包含 `03_CANDIDATE_SKILL.md`。
- candidate 输入不包含 target golden。
- candidate 输入不包含 target rubric。
- candidate 输入不包含 neighbor xpert golden evidence pack。

solver contract 一致性检查：

- impact contract 包含「附件未提供精确时限/预算/KPI 时必须标注建议值或待补证」。
- approval contract 包含「附件未提供固定期限时必须标注待审批/待补证」。
- 该 overlay 不提供正确数值。
- approval overlay 不点名具体缺失事实。
- impact manifest 的 `required_output_fields_count` 为 7。
- approval manifest 的 `required_output_fields_count` 为 9。
- 两个 tid 的 solver 输入均包含 `decision_gap_ledger` schema。

泄漏扫描：

- adjusted rubric 的 `pass_standard`、`tolerance`、`boundary`、`failure_mode` 未出现在非附件 solver 输入。
- 目标分数、ACT 编号、固定追责期限和 xpert 绝对路径未出现在非附件 solver 输入。
- 扫描结果为 0 hit。

生成物一致性：

- 两个 adjusted task 的非 rubric 字段与 original task 语义一致。
- `source`、`input_profile`、`arms`、`execution_plan` 均未变化。
- `scripts/build_errata_adjusted_tasks.py --check` 返回 `status=ok` 且 `drift=[]`。

runner Linkage 检查：

- `load_task_yaml(tid, 'errata-adjusted-v1-final-check')` 能解析 adjusted task。
- `build_judge_prompt` 能生成包含 `errata_adjusted_v1` 的 judge prompt。
- impact judge prompt 包含平台级映射缺失判据。
- approval judge prompt 包含联系方式/生效日期缺失判据。

## 下一步门禁

在完成付费复测前，必须先确认预算与范围。建议下一步为：

1. 用 adjusted 题目包跑 2 个 tid × 3 臂 × v2 contract。
2. 使用独立 `--batch-id`。
3. 使用 adjusted rubric judge。
4. 比较 candidate、no_skill、existing_skill 的 adjusted rubric pass、boundary、contract violation、成本。
5. 复测前重新报告预算，不自动执行。
6. adjusted 复测只能在同一 adjusted batch 内比较三臂。
7. adjusted solver contract 增加了待补证必报说明。
8. 不把 adjusted pass rate 与 original v2 pass rate 直接解释为纯 skill 效应。

## 证据

- `eval/tasks/public-opinion-crisis/errata-adjustments-v1.yaml`
- `eval/tasks/public-opinion-crisis/required-output-fields-errata-adjusted-v1.yaml`
- `eval/tasks/public-opinion-crisis/errata-adjusted/7709037414816649002.yaml`
- `eval/tasks/public-opinion-crisis/errata-adjusted/7709037448730300203.yaml`
- `scripts/build_errata_adjusted_tasks.py`
- `scripts/run_task_eval_claude.py`
- `tmp/task-eval/errata-adjusted-v1-final-check/batch-manifest.json`
