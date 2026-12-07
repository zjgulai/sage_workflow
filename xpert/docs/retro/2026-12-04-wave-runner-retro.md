---
title: Xpert 答案资产包批量生产复盘（wave_55~wave_96 连跑）
doc_type: knowledge
module: xpert-batch
topic: wave-runner-retro
status: stable
created: 2026-12-04
updated: 2026-12-05
owner: self
source: ai
---

# Xpert 批量生产复盘：42 波连跑、766 题答案资产包

## 0. 规模与效率事实

- 任务总量 766 题，wave_55~wave_96 共 42 波连跑；至复盘时 ready 732/766（95.6%），closeout commit 68 个。
- 单波标准循环：预侦察 → brief → dispatch（5-7 个后台子代理并行）→ 验收 → closeout → 立即开下一波，单波壁钟时间约 1.5-3 小时，瓶颈在子代理生成而非编排。
- 关键效率杠杆：**上一波生成期预侦察下一波**（wave_69 起全量覆盖，后期进化为一键批量预侦察 3-5 波）；**P1/P2 结构参照包固定**免去每题重新设计。
- 事故率：约 42 波中 10 波发生子代理事故（早夭/越权/空转/rate limit），全部抢救成功，**零题目返工重做、零 closeout 阻塞超过 1 小时**。

## 1. 坑点提炼（按复发频率排序，每条附根因与对策）

### P-01 子代理早夭（最高频，三种形态）

| 形态 | 案例 | 根因 | 对策 |
|---|---|---|---|
| 进度消息后零产出即终 | wave_65 T6/T7、wave_73 T3 | agent 把「我现在开始写 gen_data.py」当成交付报告发出后结束 | resume 续作；无效则带「分块写入」硬指令再 resume |
| 巨型 write 超限 | wave_73 T3（1800 行 gen_data.py 一次写） | 单次 write 超 agent 输出上限 | prompt 预置**防早夭提示**：>1000 行必须分块（write 400 行骨架+edit 追加）——wave_74 起零复发 |
| 连接错误早夭 | wave_81×4、wave_85×4、wave_86×1 | 子代理通道连接故障，与任务内容无关 | 磁盘零产物/半成品直接重派新 agent；半成品（如 1321 行 gen_data.py 已写未运行）可让新 agent 续跑 |

**抢救矩阵**：通知到手先 `ls` 验磁盘 → 包完整则 QA 直接验收（不看报告看产物）→ 不完整则同会话 resume → resume 仍夭折用分块指令 → 跨会话/连接错误一律重派。

### P-02 rate limit / 空转 agent（中频）

- wave_62 T3：agent 报 rate limit 死亡，**但磁盘产物完整且 QA 全绿** → 按产物验收，不重派。教训：验收对象是磁盘不是 agent 报告。
- wave_62 T2：agent 存活但 1 小时零产出空转 → 重派替补；原 agent 后来迟到完成，closeout 时以先入库者为准、确认无冲突即可。教训：空转超 ~30 分钟即可重派，不必苦等。

### P-03 子代理越权改 docs/tasks/README.md（中频，红线型）

- wave_63 T6、wave_69 T6 两次发生：agent 自发给自己加索引行+改计数。**根因**：任务书里「写 docs/tasks/<tid>.md」被泛化理解为维护索引。
- 对策：prompt 红线写死「严禁改 README.md（含新增索引行）」；closeout 必须 `git diff` 核查，发现则 `git checkout` 回滚，索引只由 closeout 统一追加。

### P-04 ability 后缀异常形态（高频判例，已固化规则）

- 平台 meta 的 ability 串存在三种形态，**项数与后缀 N 的关系决定处理方式**：
  1. 项数 = N-1（如 `[5/6]`+5 项）→ 剥后缀写 ability_options + pick 全选 → builder 合成 `[N/N]`
  2. 项数 ≠ N（如 `[3/6]`+4 项、`[5/6]`+6 项、`[4/6]`+6 项、`[5/5]`+4 项）→ **verbatim 照抄**：spec 只写 ability 整串含后缀，不写 options/pick
  3. 判据来源：参考包自身 answer.json 的出厂形态（平台已接受的形态照抄即安全）
- 无论哪种，answer.json 能力串 `[N/M]` 后缀全文件**恰出现 1 次**是硬验收点。

### P-05 参考包品牌污染（结构性风险）

- 7705056*/7705057* 参考包内容字段普遍含旧品牌词（朵芽/Dooya/乐购优品）。**只许提取 spec.json 的 meta 三件套**（skill_desc/roles/ability），严禁读 prompt/golden/steps/xlsx/gen_data——包括通过 code_search 子代理间接读取（wave 早期有 agent 试图绕道，已堵死）。
- 双参考包同 s3 时两组 meta 变体可**天然支撑双题分化**（wave_76 供应能力 A/B 变体先例），变体选型以 ability 文本语义为准。

### P-06 品牌扫描假阳性

- gen_data.py 内含 BANNED 词表字面量（扫描器自身定义）必然命中——判净规则：命中仅在 gen_data.py 的 BANNED 定义行则净；xlsx 需解包扫 sharedStrings.xml+worksheets XML。

### P-07 数字工程陷阱（每题必修级）

1. **非确定性 hash**：`hash(str)` 受 PYTHONHASHSEED 盐化每次运行不同 → 确定性种子公式（`sid_num*7919+attempt*104729`，wave_74 T3 案例）
2. **判例命中**：恰压线/舍入边界判例随机搜索命中率可低至 0.02%（wave_75 T4 折扣率 0.101563）→ **确定性构造**（指定分母/价格使比率精确落边界）+ 断言
3. **Decimal vs float .xx5 边界**：Excel ROUND_HALF_UP 与 Python float 在 .xx5 分歧 → 全链路 Decimal 或调整参数避开边界（wave_75 T1 私域 markup -0.05→-0.06 三连调案例）
4. **附件泄漏**：附件只含输入/规则，结果数字只能出现在 deliverables——wave_74 T6 附件01 曾泄漏「已拒收90条」、wave_75 T4 NOTE_POOL 判例备注泄漏，均需中性化
5. **Excel 公式雷区**（gen_data 编写须知全集）：`=`开头中文被误判公式；OOXML 缓存需二次注入；`_xlfn.STDEV.S` 前缀；IF 急求值除零需 MAX(分母,1) 守卫；VLOOKUP 内 `&` 拼接不支持用 CONCAT 或字面量；COUNTIFS 判据必须显式字面量；日期缓存转 Excel serial；空串缓存 data_only 读为 None；TASK.md 表格 ability 的 `|||` 必须转义 `\|\|\|`；`re`/`sys` 等模块名勿被变量遮蔽。

### P-08 wave_plan 与实际不符（低频但要命）

- wave_95 预侦察发现 pilot 口径 2 题 vs 实际 3 行不符。对策：每波开波必须以 wave_plan.json 当场查询为准，不信任何预写表格；pilot 已提交题（7709037410340310803、7709037526645149459）直接翻 ready 不重复生成。

### P-09 跨会话 handoff 断代

- background 子代理绑定会话，跨会话不可 resume。handoff 契约：新会话第一步磁盘盘点 → 完整验收/不完整重派；`tmp/wave_runner_state.md` 落盘 agent_id 映射+计数是防上下文压缩/换会话的唯一可靠断点。

## 2. 高效率经验（可复制杠杆）

1. **并行度设计**：每题一个 background subagent，同波 5-7 个全并行；生成期编排者做下一波预侦察，编排者自身零等待。
2. **brief 预写制**：meta 逐字内联进 brief，子代理零侦察直接开工；brief 同时是红线载体（禁改 README/禁碰参考包/防早夭提示）。
3. **验收门禁自动化**：`tmp/qa_package.py` 单命令 94 行结构/目录/计数全查，P1 `0/0` P2 恰 `0/2` 双口径明确，closeout 批量 5-7 题一次跑。
4. **产物计数硬约束**：tmp=7/att=5/del=1 一眼体检；answer.json 94 行=70 rubric+24。
5. **数字实算纪律**：stats.json 断言闭合+金额勾稽差=0+公式语义独立复算，三道保险使「验收」退化为跑脚本而非人工审阅。
6. **分批预侦察进化**：后期用一个侦察 subagent 一次性预侦察 3-5 波（wave80-82/83-85/92-96 三批搞定），开波时间压缩到分钟级。

## 3. 沉淀物索引

- 可触发 skill：`.devin/skills/xpert-wave-runner/SKILL.md`（本复盘的操作版）
- 流水线模板：`tmp/package_template/`（build_form_assets.py/gen_task_answer.py/xlsx_common.py）
- 门禁：`tmp/qa_package.py`
- 断点史：`tmp/wave_runner_state.md`
- brief 范式：`tmp/wave77_brief.md`（含 verbatim meta 内联格式）
- 结构参照：P1=`answers/7709037538661404459/tmp/gen_data.py`，P2=`answers/7709037458021568297/tmp/gen_data.py`
- handoff 契约：`tmp/handoff_wave_runner_prompt.md`

## 4. 未 encode 的模糊地带（诚实清单）

- 子代理「连接错误早夭」是平台侧故障，无法从任务侧预防，只能靠磁盘盘点+重派兜底。
- P1 双题同 s3 的场景分化依赖人工设计（常态/大促、全链路/专项、出口/目的国），暂无机械规则；分不好会产生内容雷同，需在 brief 写死各自侧重。
- meta_hit=true 但 grep 不到参考包的降级路径（按 P2 口径处理）只在 wave_67 用过一次，样本不足。

## 5. 后续去向（2026-12-05 回写）

本复盘的方法论已被吸收进 lute_skills_starlink 工作台（GitHub: `zjgulai/lute_skills_starlink`，private）：

- 生命周期规范：`docs/workflows/skill-lifecycle-workflow.md`（ADR-0001，issue #11）
- 本 skill 的孵化迁移版：`under_review_skill/xpert-wave-runner/`（frontmatter 补全 schema 字段、品牌私有上下文拆至 `references/business-context.md`、坑位全集拆至 `references/pitfalls.md`）
- 本文档继续作为**坑位事实源**，不复制不改写；工作流文档只引用本文档作为案例证据（§2 路径 A、§7 案例索引）。
