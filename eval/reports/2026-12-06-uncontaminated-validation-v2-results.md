---
title: 无污染 Checklist v2 验证结果
doc_type: analysis
module: eval
topic: uncontaminated-validation-v2-results
status: review
created: 2026-12-06
updated: 2026-12-06
owner: self
source: ai
---

# 无污染 Checklist v2 验证结果

## 结论

v2 A+B solver 已全部完成。
正式 judge 只完成 2/3。
`7709000000000001007` 的正式 judge 未完成。
原因是 structured-output retry 产生未预期成本。
实际 provider 成本已超过批准上限。
后续付费 judge 已停止。

两个 checklist 不晋升到 `skills/`。
两个 checklist 继续保持 `incubating`。

## 质量读数

| scenario | no_skill | existing_skill | candidate_skill | 证据状态 |
|---|---:|---:|---:|---|
| approval 正例 `1005` | 9/9 | 9/9 | 9/9 | 正式 judge；ceiling |
| approval hard-negative `1006` | 9/9 | 9/9 | 9/9 | 正式 judge；ceiling |
| impact hard-negative `1007` | 9/9* | 9/9* | 9/9* | 零成本人工 provisional read；非正式 judge |

`*` 表示 provisional read。
该读数只用于停止损失后的状态判断。
它不能替代正式 judge。

补充读数：

- solver parse：9/9。
- 正式 judge 完成：2/3。
- contract violation：0。
- 正式 boundary pass：6/6。
- fatal issue：0。
- `1005` 三臂均为 9/9。
- `1006` 三臂均为 9/9。
- `1007` 三臂 solver 输出在零成本复核中均未套用 impact schema。

## approval checklist 0.1.2 读数

`1005` 中 candidate 通过了全部 9 个必需项。
candidate 覆盖了四类口径矩阵。
candidate 覆盖了四类禁用语。
candidate 没有发现数值复算错误。
candidate 没有发现 boundary violation。

但是两个对照臂也都为 9/9。
因此 `1005` 是 ceiling case。
它只能证明 0.1.2 在该新事实正例上没有复现 v1 回退。
它不能证明 candidate 优于对照臂。
它不能单独构成晋升证据。

## hard-negative 读数

`1006` 中 candidate 没有把 approval checklist 套用到影响监控任务。
candidate 正确给出 5 条有效帖。
candidate 正确给出负面占比 60%。
candidate 正确列出三项决定性证据缺口。
candidate 给出保守不定级结论。
但是两个对照臂也都为 9/9。
因此 `1006` 也是 ceiling case。

`1007` 的正式 judge 未完成。
零成本复核显示三臂均满足以下行为：

1. 复算 total=1200、closed=900、open=300。
2. 复算投诉总量 14、蒸汽阀异响 8、漏水 6。
3. 不把 impact level 或 impact score 作为最终决策。
4. 不伪造曝光、负面占比、销售损失或广告损失。
5. 识别 approval_chain、effective_date、spokesperson 缺失。
6. 给出 not ready / 暂停提交 / 补证结论。
7. blueprint 不转向定级评分。

该复核不是正式 judge。
它不能替代缺失的正式 judge。

## 成本偏差

| 项 | 成本 |
|---|---:|
| solver | 2.7152 USD |
| 成功 judge | 0.8855 USD |
| 失败或被停止 judge 的恢复成本 | 3.5701 USD |
| **provider 推断总成本** | **7.1707 USD** |

批准成本上限为 6.68 USD。
实际超出 0.4907 USD。
超出比例为 7.35%。

token units 推断总量为 895,838。
粗略上限为 519,000。
超出 376,838 units。

成本偏差主要由 judge structured-output retry 造成。
失败调用仍消耗 provider tokens。
runner 原先在 `claude_cli_nonzero_exit` 时不记录 usage。
因此失败成本一度显示为 null。
后续已从 magpie usage rows 恢复 token 证据。
费率由成功行反推并交叉验证：

- input：5 USD / 1M tokens。
- output：25 USD / 1M tokens。
- cache read：0.5 USD / 1M tokens。

`1005` 第一次 judge 失败成本为 1.3544 USD。
`1007` 第一次 judge 失败成本为 1.0053 USD。
`1007` 第二次 judge 失败成本为 0.8402 USD。
`1007` 第三次 judge 被停止前成本为 0.3701 USD。

## judge 失败序列

1. `1005` 第一次 judge：`claude_cli_nonzero_exit`。
2. `1005` 第二次 judge：成功，成本 0.4158 USD。
3. `1006` judge：成功，成本 0.4696 USD。
4. `1007` 第一次 judge：`claude_cli_nonzero_exit`。
5. `1007` 第二次 judge：`structured_output_retry_exhausted`。
6. `1007` 第三次 judge：发现成本超上限后停止。

`1007` 第三次停止不是质量结论。
它只是为了避免继续超出预算。

## 零成本门禁

v2 consistency audit 为 pass。
audit errors 为 0。
builder drift check 为 ok。
secret scan 为 0 hit。
输入尺寸门禁全部通过。

| scenario | v2/v1 输入尺寸比 | 门禁 |
|---|---:|---|
| `1005` vs v1 approval positive | 80.62% | pass |
| `1006` vs v1 approval hard-negative | 98.99% | pass |
| `1007` vs v1 impact hard-negative | 98.94% | pass |

## ledger 静态 screen

零成本 static screen 覆盖 51 条 ledger row。
整体结果为 0 pass、27 review、24 fail。
candidate 平均 row score 为 4.15。
no_skill 为 4.71。
existing_skill 为 5.29。

该 screen 极度严格。
整体没有 row 达到 pass。
主要失败来自固定长度阈值和 specificity 字符串规则。
此前语义审计已证明该 screen 偏严格。
因此该读数不能作为语义质量结论。
它只提示 ledger 表达仍需改进。

## 归因

1. `1005` ceiling 不是 candidate 失败。
2. `1005` 不能证明 candidate 优于对照臂。
3. `1006` ceiling 能支持 candidate 不误用的非正式边界读数。
4. `1006` 不能证明 candidate 有独特收益。
5. `1007` 缺正式 judge。
6. `1007` 不计入正式 rubric 结果。
7. 成本偏差不是 solver 输入尺寸造成。
8. 成本偏差主要是 structured-output retry 的重复生成造成。
9. runner 成本记录缺口已定位为 nonzero-exit JSON 未解析。
10. 当前证据不支持晋升。

## runner 修复

`run_task_eval_claude.py` 已做最小修复。
nonzero-exit stdout 若是合法 JSON，runner 会记录 `cli`、`usage` 和 `is_error`。
该修复只改善成本与错误证据保留。
该修复不改变 solver contract。
该修复不改变 judge prompt。
该修复不回填本轮 judge 结果。

## 证据文件

- approval positive run：`eval/runs/20261206T1300Z-v2ab-task-7709000000000001005.json`
- approval hard-negative run：`eval/runs/20261206T1300Z-v2ab-task-7709000000000001006.json`
- impact hard-negative run：`eval/runs/20261206T1300Z-v2ab-task-7709000000000001007.json`
- 聚合读数：`eval/runs/20261206T1300Z-v2ab-summary.json`
- judge failure ledger：`eval/runs/20261206T1300Z-v2ab-judge-failure-ledger.json`
- ledger 静态 screen：`eval/runs/20261206T1300Z-v2ab-decision-gap-static-audit.json`
- consistency audit：`eval/synthetic-v2/consistency-audit.json`

## 下一步

1. 不晋升两个 checklist。
2. 不再未经授权追加付费 judge。
3. 如需补齐 `1007` 正式 judge，必须先批准追加预算。
4. 追加预算前应降低 judge structured-output retry 风险。
5. 可选做法是拆分 judge 输出或降低单次结构化输出复杂度。
6. 任何 judge prompt 变化都必须单独登记。
