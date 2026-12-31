---
name: xpert-wave-runner
description: |
  Xpert 标注项目答案资产包批量生产的波次编排器。当用户要求继续/恢复 xpert 答案包批量生产、执行 wave 连跑、开波/closeout、抢救早夭子代理，或提到「棉朵BloomBaby 答案包」「wave_plan」「从断点恢复继续执行」时使用。覆盖 wave_plan 状态机、G1~G3 前置质量门禁、P1/P2 双口径 QA 与 W0 公式缓存规范、子代理派发与抢救、closeout 八步、预侦察并行的完整 SOP。
  不适用：非 xpert 项目、单题答案制作、豆包实测提交操作（后者见 SUBMISSION_SOP）。
version: "1.1.0"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge", limitations: ["中文判例与仓库路径需人工适配"] }
  minimax: { status: "bridge", limitations: ["同 gpt"] }
triggers:
  - xpert 答案包批量生产
  - wave 连跑 / 开波 / closeout
  - 从断点恢复继续执行
  - wave_plan 状态机
  - 棉朵BloomBaby 答案包
---

# Xpert Wave Runner — 答案资产包波次编排 SOP

工作仓库为 xpert 项目根（默认仓内 `xpert/`，以下相对路径均以此为准；clone/迁移后以实际仓根替换）。品牌宇宙与私有上下文见 `references/business-context.md`。权威复盘与门禁源：`xpert/docs/retro/2026-12-04-wave-runner-retro.md`（波次编排坑位）、`xpert/docs/retro/2026-12-17-six-rework-retro.md`（六题返修防复发）及 `xpert/answers/_shared/TASK_QUALITY_GATE.md`（前置质量门禁，先读再开工）；生命周期规范见 `docs/workflows/skill-lifecycle-workflow.md`。

## 0. 断点恢复（每次会话第一步）

1. 查 `batches/wave_plan.json` 的 status 分布（ready/generating/pending）。
2. 对 generating 中的每个 tid 做**磁盘盘点**（不信 agent 报告、不信上一会话记忆）：
   - `answers/<tid>/answer.json` + TASK.md 存在 → 跑 QA 验收（§3.4 口径），通过即视为完成。
   - 只有 gen_data.py 半成品或空目录 → 按对应 `tmp/waveNN_brief.md` **重派新后台子代理**（跨会话不可 resume 旧 agent_id）。
3. 读 `tmp/wave_runner_state.md` 恢复 agent 映射/计数/事故史；之后每步追加维护它。

## 1. 前置质量门禁与流水线契约（每题不变）

### 1.1 前置质量门禁（G1~G3，开工硬门槛）

设计新题与返修重做前，必须先过三道人工门禁（脚本 PASS 不可替代语义审查，详见 `xpert/answers/_shared/TASK_QUALITY_GATE.md` 与 `references/pitfalls.md`）：

- **G1 泄漏防火墙**：输入附件仅放原始事实/规则/约束/快照；严禁逐行结论备注、翻译/摘要伪装判定标签、待判答案行做示例、定义/设计题循环输入完整成品模型、附件与交付物同名或混入 `deliverables/`/`doubao_output/` 路径。遮蔽 GT 仅读输入可直接推出结论即判 FAIL。
- **G2 专家判断张力**：默认 `difficulty="high"`，至少植入两类真实张力（多源证据冲突、缺失/过期信息、有约束边界权衡、需显式假设与升级路径），禁止退化为纯查表计算；GT 仍须可独立复算。
- **G3 口径先行与证据主权**：先锁状态词表、统计分母、时间基准日、聚合规则与容差，再写 GT 与 10×7 rubric；模拟产物严禁进入 `answer.json` 豆包区。

### 1.2 流水线契约

```
子代理写 answers/<tid>/tmp/gen_data.py（数字全实算入 stats.json，计数闭合断言，金额勾稽差=0）
→ python3 -B 运行（产出 spec.json + attachments×5 + deliverables×1）
→ （若未内联公式缓存）运行 xpert/scripts/inject_xlsx_formula_cache.py 原位补全 OOXML 公式缓存
→ python3 -B tmp/package_template/build_form_assets.py answers/<tid>/tmp/spec.json
→ python3 -B tmp/qa_package.py answers/<tid>
```

产物硬约束：`answer.json` 94 行（rubric 70=10组×7，第10组加分项）、attachments/ 恰 5 xlsx、deliverables/ 恰 1 xlsx（真实公式+OOXML 缓存，回读/语义复算零误差；说明文本禁以 `=` 开头误存公式）、tmp/ 恰 7 文件、`docs/tasks/<tid>.md` 档案。若 `gen_data.py` 未内联写入公式缓存，调用 `xpert/scripts/inject_xlsx_formula_cache.py <xlsx_or_tid_dir>` 原位注入 `<v>` 缓存（仅修缓存不改公式/结构）。

结构参照（勿抄业务内容）：P1=`answers/7709037538661404459/tmp/gen_data.py`，P2=`answers/7709037458021568297/tmp/gen_data.py`。

## 2. ability 后缀判定与 P2 回填（开工前必须先判形态）

| meta 形态 | 处理 |
|---|---|
| 项数 = 后缀 N-1（`[5/6]`+5 项） | 剥后缀写 ability_options，ability_pick=[0..4]，builder 合成 `[N/N]` |
| 项数 ≠ 后缀 N（`[3/6]`+4项 / `[5/6]`+6项 / `[4/6]`+6项 / `[5/5]`+4项） | **verbatim**：spec.json 只写 ability 整串含后缀，不写 options/pick，builder 透传 |
| P2（`meta_hit=false`）离线占位 | `spec.json` 归一为 `待领题后按平台技能能力选项勾选（spec-pending）[0/0]`（`ability_pick=[]`），离线 QA 恰 `0 FAIL / 2 WARN` |

- **P2 领题回填**：领题抓取平台真实 `skill_desc/roles/ability_options` 后，执行 `python3 -B xpert/scripts/backfill_p2_meta.py <tid> --meta-json <file_or_json>` 一键更新 `spec.json`、重建表单资产并复跑 QA 至 `0 FAIL / 0 WARN`。
- **硬验收**：answer.json 能力串 `[N/M]` 后缀全文件**恰 1 次**。判据以参考包自身 answer.json 出厂形态为准。meta 提取铁律与参考包污染红线见 `references/pitfalls.md` §品牌与参考包。

## 3. 每波 SOP

### 3.1 开波（可在上一波生成期提前完成）

1. 查 wave_plan.json 本波任务明细（tid/priority/s2/s3/meta_hit）——**以当场查询为准**，不信预写表格。
2. P1 题找参考包：`grep -rl "<s3名>" answers/7705056*/ answers/7705057*/ | grep spec.json`，只提取 meta 三件套；grep 不到先扩 `7705*` 全前缀，仍无则降级按 P2 口径并记录。
3. 写 `tmp/waveNN_brief.md`（范式：`tmp/wave77_brief.md`）：通用要求+陷阱清单+ability 判定+meta 逐字内联+**同 s3 双题场景区隔**（常态/大促、全链路/专项、出口/目的国等，必须写死各自侧重防内容雷同）。
4. wave_plan 翻 generating → commit `wave_NN dispatch: <工作流> N 题 generating`。
5. 派发：每题一个 `run_subagent(subagent_general, is_background=true)`，同波全并行；记录 agent_id 映射到 state 文件。

### 3.2 子代理 prompt 必备骨架

```
仓库 <xpert 仓根>；品牌与红线见 references/business-context.md
 tid / s2 / s3 / priority(P1|P2)
先读 tmp/waveNN_brief.md（权威，meta 逐字内联）
场景：<写死场景侧重 + 与同波TX的区隔>
标准流程5步（gen_data→[必要时 inject_xlsx_formula_cache]→build_form_assets→qa_package→TASK.md→docs）
前置门禁：严格过 G1(输入零泄漏)/G2(difficulty=high+双张力)/G3(口径先行+禁模拟入豆包区)
QA 口径：P1 0 FAIL/0 WARN；P2 离线占位([0/0])恰 0 FAIL/2 WARN（领题 backfill 后 0 FAIL/0 WARN）
红线：禁 attempt_input/；严禁改 docs/tasks/README.md（索引由 closeout 统一维护）；
      禁改 wave_plan/package_template；python3 -B；零 __pycache__/.DS_Store；禁 git commit；
      禁碰 answers/7705056*/7705057* 内容字段；品牌禁词见 business-context
防早夭：gen_data.py 超 ~1000 行必须分块写入（write 前 ~400 行骨架 + edit/追加）
完成后报告：QA 结果/关键实算数字/[N/M]后缀核验/红线自查
```

### 3.3 跟踪与抢救矩阵

完成通知到手**先验磁盘再采信**：

| 磁盘实况 | 处置 |
|---|---|
| 产物完整 | 直接 QA 验收（哪怕 agent rate-limit 死亡/报告残缺） |
| 空壳/半成品，agent 同会话可 resume | resume 续作；再夭折则带「分块写入」硬指令 resume |
| 空壳，连接错误/跨会话 | 直接重派新 agent（半成品可提示续跑） |
| agent 存活但 >30min 零产出空转 | 重派替补；原 agent 迟到完成时以先入库为准、closeout 查冲突 |

closeout 前必查 `git diff docs/tasks/README.md`——子代理越权改索引（wave_63/69 两次复发），发现即 `git checkout` 回滚。

### 3.4 closeout 八步（全部通过后立即开下一波）

1. 批量 QA 全题：P1 全 `0 FAIL/0 WARN`；P2 离线占位（`spec-pending [0/0]`）各恰 `0 FAIL/2 WARN`（领题用 `xpert/scripts/backfill_p2_meta.py` 回填后须转 `0 FAIL/0 WARN`）；漏公式缓存题先跑 `xpert/scripts/inject_xlsx_formula_cache.py` 补齐再验
2. 品牌与泄漏扫描：文本+xlsx 解包 XML；gen_data.py 内 BANNED 字面量命中判净；确认附件零 `deliverables/`/`doubao_output/` 污染及遮 GT 盲检无泄漏
3. 垃圾扫描：attempt_input/__pycache__/.DS_Store 零残留
4. 计数：tmp=7/att=5/del=1 逐题
5. 越权检查：`git status` 除 answers/docs/tasks 新增、tmp 工具文件、wave_plan 外无改动
6. README 尾部补行（格式 `| [tid](tid.md) | 零售电商 | <s2> | <s3> | 待领取 | 10 | 否 |`）+ 计数行+N
7. wave_plan 翻 ready → commit `wave_NN closeout: <工作流> N 题 ready`（message 附各题关键数字，参照 git log 先例）
8. 更新 `tmp/wave_runner_state.md` → **立即开下一波**（顺序连跑不询问）

## 4. 效率杠杆与成功标准

- **预侦察并行**：子代理生成期编排者不等待——预侦察下一波（或多波批量，一次预侦察 3-5 波）写 brief。
- **pilot 题**：已提交平台题 wave_plan 直接翻 ready，不重复生成。
- **数字实算纪律**：stats.json 闭合断言+金额勾稽差=0+公式语义复算，使验收退化为跑脚本。
- **gen_data.py 编写雷区**：见 `references/pitfalls.md`（发给子代理的陷阱清单全集）。

**成功标准**：单波 QA 批量全绿 + closeout commit 落地 + 下一波 dispatch 紧随；全程 wave_plan 全 ready，零内容返工，事故全部有抢救记录入 state 文件。
