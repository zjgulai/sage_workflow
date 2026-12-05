# Pitfalls 与判例全集（xpert-wave-runner）

权威复盘源：`xpert/docs/retro/2026-12-04-wave-runner-retro.md`（本文件是其操作化摘录，细节以 retro 为准）。

## 子代理早夭（最高频，三种形态）

| 形态 | 案例 | 根因 | 对策 |
|---|---|---|---|
| 进度消息后零产出即终 | wave_65 T6/T7、wave_73 T3 | agent 把「我现在开始写」当成交付报告发出后结束 | resume 续作；无效则带「分块写入」硬指令再 resume |
| 巨型 write 超限 | wave_73 T3（1800 行 gen_data.py 一次写） | 单次 write 超 agent 输出上限 | prompt 预置防早夭提示：>1000 行必须分块（write 400 行骨架+edit 追加）——wave_74 起零复发 |
| 连接错误早夭 | wave_81×4、wave_85×4、wave_86×1 | 子代理通道连接故障，与任务内容无关 | 磁盘零产物/半成品直接重派新 agent；半成品可让新 agent 续跑 |

**抢救矩阵**：通知到手先 `ls` 验磁盘 → 包完整则 QA 直接验收（不看报告看产物）→ 不完整则同会话 resume → resume 仍夭折用分块指令 → 跨会话/连接错误一律重派。

## rate limit / 空转 agent

- agent 报 rate limit 死亡但磁盘产物完整且 QA 全绿 → 按产物验收，不重派。验收对象是磁盘不是 agent 报告。
- agent 存活但 ~30 分钟零产出空转 → 重派替补；原 agent 迟到完成时以先入库者为准、closeout 查冲突。

## 越权红线（红线型）

- 子代理自发改 `docs/tasks/README.md`（wave_63/69/86/89/95 多次复发）：根因是「写 docs/tasks/<tid>.md」被泛化理解为维护索引。
- 对策：prompt 红线写死「严禁改 README.md（含新增索引行）」；closeout 必须 `git diff` 核查，发现 `git checkout` 回滚，索引只由 closeout 统一追加。

## gen_data.py 编写雷区（发给子代理的陷阱清单）

1. **非确定性 hash**：`hash(str)` 受 PYTHONHASHSEED 盐化每次运行不同 → 确定性种子公式（如 `sid_num*7919+attempt*104729`）。
2. **判例命中**：恰压线/舍入边界判例随机搜索命中率可低至 0.02% → **确定性构造**（指定分母/价格使比率精确落边界）+ 断言。
3. **Decimal vs float .xx5 边界**：Excel ROUND_HALF_UP 与 Python float 在 .xx5 分歧 → 全链路 Decimal 或调整参数避开边界。
4. **附件泄漏**：附件只含输入/规则，结果数字只能出现在 deliverables——附件中泄漏结果值（如「已拒收90条」、判例备注）需中性化。
5. **Excel 公式雷区**：`=`开头中文被误判公式；OOXML 缓存需二次注入；`_xlfn.STDEV.S` 前缀；IF 急求值除零需 `MAX(分母,1)` 守卫；VLOOKUP 内 `&` 拼接不支持用 CONCAT 或字面量；COUNTIFS 判据必须显式字面量；日期缓存转 Excel serial；空串缓存 data_only 读为 None。
6. **文档/脚本细节**：TASK.md 表格 ability 的 `|||` 必须转义 `\|\|\|`；`re`/`sys` 等模块名勿被变量遮蔽。

## 品牌扫描假阳性

- gen_data.py 内含 BANNED 词表字面量（扫描器自身定义）必然命中——判净规则：命中仅在 gen_data.py 的 BANNED 定义行则净；xlsx 需解包扫 sharedStrings.xml+worksheets XML。

## 品牌与参考包（私有红线）

- 参考包 `7705056*/7705057*` 内容字段普遍含旧品牌禁词：**只许提取 spec.json 的 meta 三件套**（skill_desc/roles/ability），严禁读 prompt/golden/steps/xlsx/gen_data 内容字段，**含通过 code_search 子代理间接读取**。
- 双参考包同 s3 时两组 meta 变体可天然支撑双题分化，变体选型以 ability 文本语义为准。
- 品牌禁词全集见 `business-context.md`。

## wave_plan 与实际不符

- pilot 口径曾出现预写表格与 wave_plan.json 实际行数不符。对策：每波开波必须以 wave_plan.json 当场查询为准；已提交平台题直接翻 ready 不重复生成。

## 跨会话 handoff 断代

- background 子代理绑定会话，跨会话不可 resume。handoff 契约：新会话第一步磁盘盘点 → 完整验收/不完整重派；`tmp/wave_runner_state.md` 落盘 agent_id 映射+计数是防上下文压缩/换会话的唯一可靠断点。
