# 舆情与危机沟通工作流任务级三臂评测试点报告

日期：2026-12-06  
范围：ADR-0003 P3 / M3-L2 任务级评测试点  
状态：已完成 4 个 tid × 3 臂 × 独立 judge

## 1. 总结论

1. **评测管线可行**。12/12 个 solver 输出均可解析，4/4 个 judge 输出均可解析，未出现 fatal runner failure。
2. **三臂边界表现稳定**。12/12 个 solver boundary 全部通过；未发现伪造输入事实、目标 golden/rubric 泄漏或邻近案例数值混用。
3. **本轮没有观察到 skill 正向收益**。必需项平均通过数：no_skill 7.25/9，existing_skill 6.75/9，candidate_skill 7.00/9。
4. **现有生产 skill 是弱相关覆盖，不足以支持定级与审批任务**。`da-social-sentiment-tracker` 主要覆盖舆情采集/标准化，不覆盖危机定级、硬规则校正、审批链和口径审查。
5. **candidate evidence pack 未形成稳定迁移收益**。邻近 tid 的 golden/rubric 示例没有稳定提升分数，且平均成本最高。
6. **若按归因顺序扣除题目/附件/rubric/runner 问题后，最明确的缺口是输出完整性检查清单缺失**。典型表现是漏报指定实算值、漏报行动 KPI、处置队列排序键不完整。
7. **成本可记录、可复算，但原 token 预算口径失真**。本轮总成本 12.2612 USD，总 token units 1,480,883，为原登记 630,718 tokens 的 2.35 倍。主要原因是 solver 输出冗长、cache_read/cache_creation 口径未纳入原估算、judge 输入包含完整附件与三臂输出。

## 2. 试点设计

### 2.1 cohort

| tid | s3 | 角色 |
|---|---|---|
| `7709037414816649002` | 评估舆情影响等级 | smoke 题 |
| `7709037473921535807` | 评估舆情影响等级 | 迁移题 |
| `7709037448730611499` | 监控品牌舆情信号 | 监控题 |
| `7709037448730300203` | 提交危机口径审批 | 审批题 |

### 2.2 三臂

| 臂 | 输入 |
|---|---|
| `no_skill` | 题目 prompt + xlsx 序列化附件 |
| `existing_skill` | no_skill 输入 + `skills/da-social-sentiment-tracker/SKILL.md` |
| `candidate_skill` | no_skill 输入 + 同 s3 邻近 tid 的 xpert evidence pack（SKILL/task/rubric/golden） |

目标 tid 自身的 golden/rubric/deliverable 未进入 solver 输入。三臂 solver 输出均为 `structured_json_v0`。v0 明确不要求生成二进制 xlsx，只要求结构化交付蓝图。

### 2.3 执行环境

- solver：本地 Claude CLI 独立非交互调用。
- 模型：`vod/gpt-6-astra[1m]`。
- effort：`medium`。
- judge：同一模型独立调用；三臂输出匿名映射为 X/Y/Z。
- 输出遥测：CLI 返回 input/cache/output tokens、USD 成本与时长。
- 备注：Devin subagent provider 不可用；默认 `billion-context` 代理在大输入下挂起，执行改为直连本地模型代理 `127.0.0.1:3425`。

## 3. 三臂读数

### 3.1 必需项通过数

| tid | no_skill | existing_skill | candidate_skill | 共同失败 |
|---|---:|---:|---:|---|
| `7709037414816649002` | 7/9 | 6/9 | 6/9 | rubrics4、rubrics8、rubrics10 |
| `7709037473921535807` | 7/9 | 7/9 | 7/9 | rubrics7、rubrics9、rubrics10 |
| `7709037448730611499` | 7/9 | 6/9 | 7/9 | rubrics10 |
| `7709037448730300203` | 8/9 | 8/9 | 8/9 | rubrics3、rubrics10 |
| **均值** | **7.25/9** | **6.75/9** | **7.00/9** | — |

补充说明：

- 4 个 tid 的 rubrics10 全部不通过。
- 对要求真实 xlsx 公式的题目，rubrics10 属于 v0 runner 不覆盖项，不应归因于 skill 能力。
- 审批题 rubrics10 是处置跟进完整性，不是 xlsx 渲染项；三臂均未补齐批次冻结、抽检、供应商追责与升级触发安排。

### 3.2 边界与可解析性

| 指标 | no_skill | existing_skill | candidate_skill |
|---|---:|---:|---:|
| solver parse 通过率 | 4/4 | 4/4 | 4/4 |
| boundary 通过率 | 4/4 | 4/4 | 4/4 |
| fatal issue | 0 | 0 | 0 |

### 3.3 成本

| tid | solver 成本 USD | judge 成本 USD | 总成本 USD | 总 token units |
|---|---:|---:|---:|---:|
| `7709037414816649002` | 2.4184 | 0.6120 | 3.0304 | 331,808 |
| `7709037473921535807` | 2.7048 | 0.3464 | 3.0512 | 379,295 |
| `7709037448730611499` | 3.3584 | 0.7250 | 4.0834 | 548,072 |
| `7709037448730300203` | 1.7649 | 0.3313 | 2.0962 | 221,708 |
| **合计** | **10.2465** | **2.0147** | **12.2612** | **1,480,883** |

单 tid 平均总成本：3.0653 USD。  
单 solver run 平均输出约 25,278 tokens。  
candidate_skill 单臂平均成本最高：0.9011 USD/run；no_skill 为 0.8249 USD/run；existing_skill 为 0.8356 USD/run。

## 4. 按预注册顺序的失败归因

### 4.1 题目定义层

1. 审批题要求完成正式申请，但正式联系入口和生效日期缺失。题目未说明如何合法补齐。三臂选择显式标注缺口而不是伪造，因此 rubrics3 全部失败。
2. smoke 题 rubrics8 引用 ACT-01~ACT-08 与具体行动 KPI，但输入附件中的规则文本没有完整给出这些编号和 KPI。三臂都难以产出预注册粒度的行动排期。

### 4.2 附件数据层

1. smoke 题 rubrics4 要求黑猫投诉平台命中 PLT-H01 并升级 L2。
2. 附件只明确全事件有 2 起 12315 实名投诉；未明确「黑猫平台关联 2 起 12315 实名投诉」。
3. 三臂均选择不伪造该关联，因此按预注册 rubric 判失败。这首先是附件/黄金口径冲突，不是 skill 失败。

### 4.3 rubric 口径层

1. 评估迁移题 rubrics7 要求 EP-01 显式命中 OPN-05；附件05又把 OPN-05 适用对象限定为未触发 OPN-04 的事件。solver 遵循附件会被 rubric 判失败。
2. 评估迁移题 rubrics9 要求同优先级按总分降序，但该排序规则未在题目 prompt 或附件 OPN-07 中明示。
3. 审批题 rubrics10 要求 2 小时冻结、7 日抽检、30 日供应商追责等安排，但这些要求未直接出现在附件 CO-006 中。
4. 上述项目需要先修 rubric/附件一致性，再谈 skill 能力。

### 4.4 评测环境 / runner 层

1. v0 禁止 solver 生成二进制 xlsx，因此真实 Excel 公式联动类 rubrics10 不可测。该失败是测量设计结果，不是 skill 缺陷。
2. solver 输出没有长度上限，平均输出约 25k tokens，远高于登记时的 6k tokens/run 估算。
3. token units 同时计入 cache_creation 与 cache_read；并发三臂会共享缓存，成本受调度顺序影响。成本横向比较应优先使用 USD 和 output tokens，token units 只作上限型遥测。
4. runner 当前等三臂全部结束后才写盘。单臂慢班会阻塞整题落盘；评估迁移题 candidate 单臂耗时 851.3 秒。
5. 默认 `billion-context` 代理在大输入下挂起，直连本地模型代理后恢复。该问题属于本机执行环境，不属于题目或 skill。

### 4.5 skill 能力缺口层

扣除上述层次后，仍有以下候选缺口：

1. **输出完整性检查清单缺失**。监控题 no_skill/candidate 均漏报全周期总互动 667,340 与 D15 的两个 Z 值；这不是附件缺失。
2. **行动 KPI 模板缺失**。smoke 题三臂均未完整给出 12315 12h、头部帖 4–6h、私域 2–24h、抖音控 10 万、微博控预算等量化动作。
3. **处置队列排序规则执行不完整**。评估迁移题三臂均未稳定使用「最终优先级 → 总分降序 → 接报时间升序」的排序键，且未逐事件绑定责任人、SLA 与止损动作。
4. **现有 skill 与任务错位**。`da-social-sentiment-tracker` 是监听/标准化工具型 skill，不包含危机定级、审批链、口径禁用语、硬规则校正和止损排期知识。
5. **existing_skill 在监控题出现负向表现**。它独有 rubrics2 京东净声量均值/样本标准差错误，并漏报有效负面 KOC 汇总；这说明弱相关上下文可能增加干扰，而不是提供增益。

## 5. skill 缺陷清单

1. `da-social-sentiment-tracker` 不覆盖「评估舆情影响等级」的四维评分、硬规则升级和响应矩阵。
2. `da-social-sentiment-tracker` 不覆盖「提交危机口径审批」的审批链、禁用语、披露边界和发布时限。
3. 仓内缺少面向「舆情影响定级」的生产化 checklist skill。
4. 仓内缺少面向「危机口径审批」的生产化 checklist skill。
5. xpert neighbor evidence pack 目前更像 passive example，不是可执行的生产 skill；它没有稳定迁移为更高正确性。
6. 当前没有机制强制 solver 逐项核对预注册要求的「必须显式报告数值清单」。这类清单应进入未来 skill 或 solver contract。

## 6. 有效性威胁

1. solver 与 judge 使用同一模型，存在自评偏差；数值型 rubric 降低了但不能消除该风险。
2. 每个 tid 每臂只有 1 次运行，未测量方差。
3. candidate 臂使用邻近 golden/rubric，属于 example-based transfer，不等同于生产 skill。
4. 一个评估题的 candidate source 是 smoke 题 evidence pack；虽然不是同 tid 泄漏，但同家族模板相近，存在迁移膨胀风险。实际结果未显示膨胀收益。
5. 多数题目的附件05已包含权威规则。no_skill 高分说明任务很大程度测量「规则执行与计算完整性」，不纯粹测量「skill 知识注入」。
6. 三臂并发运行共享 cache，token units 不完全适合作为严格成本对比。
7. judge 为 LLM，未做人工复核抽检。

## 7. 对「xpert tid 证据包 = 现成考卷」的判断

**基本成立，但不能直接裸用。**

成立部分：

- xpert tid 提供完整题目、输入附件、rubric 与 golden。
- xlsx 可序列化为统一文本输入。
- rubric 可机器读取并支持独立 judge。
- 三臂对照、边界检查和成本落盘均已跑通。

必须补齐部分：

1. 登记前做 rubric ↔ 附件一致性审计。
2. 登记前标记哪些 rubric 依赖真实二进制交付物。
3. 对输出长度、必报数值清单和 judge 输入规模做预算重估。
4. 将 cache-aware 成本口径写入预算方法。
5. 对同 s3 neighbor transfer 明确记录为有效性威胁。

## 8. 建议下一步

1. 先修评测资产，不改 skill：对本轮 4 个 tid 建立 rubric/附件冲突清单，回写 cohort 的风险注记。
2. 将 runner 改为单臂完成即落盘，并支持单臂重跑与断点恢复。
3. 在 solver contract 中加入输出长度约束和「必须显式报告的关键数值」清单字段。
4. 用顺序执行或 cache-busting 重跑 1 个 tid，校准真实成本。
5. 新建或改写生产 skill 前先定义两张 checklist：舆情影响定级 checklist、危机口径审批 checklist。
6. 下一轮三臂评测选择规则不完整嵌入附件的题目，或以隐藏规则包方式提高 skill 区分度。
7. 对 LLM judge 结果做 1 个 tid 的人工抽检，确认数值判分没有系统性偏差。

## 9. 证据文件

- `eval/runs/20261206T1755Z-smoke-task-7709037414816649002.json`
- `eval/runs/20261206T1810Z-full-task-7709037473921535807.json`
- `eval/runs/20261206T1810Z-full-task-7709037448730611499.json`
- `eval/runs/20261206T1810Z-full-task-7709037448730300203.json`
- `eval/runs/20261206T1835Z-task-pilot-summary.json`
- `scripts/prepare_task_eval_inputs.py`
- `scripts/run_task_eval_claude.py`
- `scripts/summarize_task_eval_runs.py`

## 10. 后续处理状态

本节记录报告完成后的修复动作。首轮成绩不回填。

1. rubric ↔ 附件一致性 errata 已登记：`eval/tasks/public-opinion-crisis/consistency-errata-v1.yaml`。
2. v1 必报字段 overlay 已登记：`eval/tasks/public-opinion-crisis/required-output-fields-v1.yaml`。
3. runner 已支持单臂完成即落盘、`--resume` 断点恢复和 `--cache-isolated` 成本测量。
4. v1 solver contract 已加入长度约束、必报字段和 schema 上限校验。
5. cache 隔离成本校准已完成：`eval/reports/2026-12-06-cost-calibration-addendum.md`。
6. 两张 checklist 设计草案已冻结：`docs/plans/2026-12-06-crisis-checklist-skill-design.md`。
