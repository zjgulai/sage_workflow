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

---

## 2026-12-17 六题返修与 Wave W0 核心防复发判例

权威复盘源：`xpert/docs/retro/2026-12-17-six-rework-retro.md` 与 `xpert/answers/_shared/TASK_QUALITY_GATE.md`。

### 一、输入泄漏四类反模式（G1 泄漏防火墙）

| 反模式 | 典型案例 | 根因与防复发规则 |
|---|---|---|
| 1. 逐行结论备注泄漏 | 8824 供应商备注写「MOQ超限/产能不足/报价超目标价」；6040 备注写「二级审核未完成/疑似失效」；3520 附件05写「正常节奏无法满足」 | 把预审意见/淘汰原因直接塞给作答者。输入附件只允许写原始事实、状态、条款、产能与约束，禁止出现「不合格/应淘汰/违规/无法满足」等结论词 |
| 2. 翻译/摘要伪装判定标签 | 4083 直播话术「中文要点」直接写「绝对化宣称」「虚假稀缺」「价格误导」「贬损竞品」 | 翻译/摘要字段只能回答「原文说了什么」，严禁代写违规类型或风险判定标签 |
| 3. 待判答案行做规则示例 | 4083 规则边界说明直接引用待判话术行作案例 | 规则示例必须抽象化或采用非答案集虚拟案例，严禁引用待判对象行 |
| 4. 循环输入完整成品模型 + 路径硬污染 | 4696「定义产品验收标准」附件04直接给出完整权重/阈值/否决模型；`7709037523147132708` 附件05 XML 含 `deliverables/` 路径串触发阻断 | 「定义/设计/制定」题输入仅给目标、规范与反例，禁给成品模型；`attachments/` 严禁与 `deliverables/`/`doubao_output/` 同名，且 XML 中零容忍 `deliverables/`、`doubao_output/`、`标准答案`、`golden response` 等硬污染标记 |

**人工审查铁律**：遮蔽 GT 仅读题面与 5 份输入附件，若不经专业判断即可直接读出关键结论，判 FAIL；须保留至少两步专家推理（证据识别 → 规则适用 → 边界权衡 → 汇总表达）。

### 二、豆包实验证据链五类失效（G3 / G5 证据主权）

1. **模拟代答污染豆包区**：`answer.json` 豆包字段出现「模拟作答」「SWE-2代答」「非真实豆包」「模拟未实测」「【模拟】」或过期标记 `pending_real_doubao` 即判 FAIL；严禁只删标记文字而不重跑真实豆包 2.1 Pro 高推理实验。
2. **结果文件混入提示词附件**：如 6040 提示词附件混入第 6 个与交付物同名的输出文件；上传前必须校验 `attachments/` 恰 5 份且与 `deliverables/`、`doubao_output/` 文件名零交集，实验前落盘文件名/大小/hash。
3. **污染会话复用**：同一会话续聊、误建会话或测试会话严禁作为正式实验证据；每题必须独立新会话，纯正文 prompt 不夹带 GT/评分标准/题号头。
4. **链接同源或证据链断裂**：分享链接与反馈链接相同（如共用同一豆包 thread）、任一链接缺失、反馈链接非豆包 thread，或输出文本与 `doubao_output/doubao_out_text.txt` 不一致，均判 FAIL。
5. **隐瞒模型误差拔高评级**：如 4083 模型将高危句误判中危（高危 9→8、中危 6→7），须如实评「基本达标」并写明实质差异，禁止为追求「优秀」篡改评价。

> 旧表单重填按「脏表单」处理：填表脚本必须幂等（先核验清理旧链接/旧评级/旧附件/多余 rubric 行，上传后轮询 chip 计数，暂存后刷新/重开验证，提交后重开 mark 页见「已完成全部题目」为唯一成功判据）。

### 三、OOXML 与 `qa_package.py` 技术深坑（Wave W0 固化）

1. **说明文字以 `=` 开头被 `openpyxl` 误存为 `<f>` 公式**：如 8824 输入单元格 `=月需求×1.5安全系数` 本意为口径说明，因以 `=` 开头被写为非法 `<f>` 公式且无 `<v>` 缓存。新题说明文字严禁以 `=` 开头；已提交历史证据保留原样作 WARN，不事后篡改。
2. **公式未加引号 `×/÷` Unicode 运算符 vs 合法单引号工作表名**：Excel 公式运算符仅认 `*`/`/`，在非引号区域出现 `×`/`÷` 属伪公式错误（未提交新包 FAIL）；而单引号包裹的工作表名（如 `'分区×时段'!B2`）属于合法引用。`qa_package.py` 必须先剥离单引号工作表名与双引号字符串字面量（`_strip_formula_quotes`）再扫描 `×`/`÷`，避免误杀合法跨表引用。
3. **`<c t="str"><v/></c>` 空字符串缓存被 `openpyxl(data_only=True)` 读成 `None`**：公式合法求值为 `""` 时，OOXML 写入 `<c t="str"><f>...</f><v/></c>`，但 `openpyxl(data_only=True)` 会将其读作 `None` 导致误报缺缓存。`qa_package.py` 需先解析 worksheet XML 收集 `t="str"` 且 `<v>` 为空的单元格集合（`_collect_empty_str_cached`）作为合法缓存放行；同时校验 read-only `dimension` 防 1×1 截断。
4. **离线公式缓存无损注入与 P2 占位归一**：当 `gen_data.py` 未内联写 `<v>` 缓存时，运行 `xpert/scripts/inject_xlsx_formula_cache.py <xlsx_or_tid_dir>` 原位注入缓存（仅修 `<v>` 与 `dimension`，不改公式/内容/结构）；P2（`meta_hit=false`）离线 `spec.json` 能力字段统一归一为 `待领题后按平台技能能力选项勾选（spec-pending）[0/0]`（QA 恰 `0 FAIL / 2 WARN`），领题提取平台真实选项后运行 `python3 -B xpert/scripts/backfill_p2_meta.py <tid> --meta-json ...` 一键回填并转 `0 FAIL / 0 WARN`。
