---
name: lute-llm-tech-research
description: |
  跟踪 Cursor、Claude Code、Claude Code Skills 及相邻主题的最新实践，输出面向实操的 Markdown 研究简报。
  当用户需要最新用法、日报周报、专题追踪、信号去噪或多来源交叉验证时使用；优先官方站点、文档、GitHub 和官方账号，社区与公众号只作补充，不作唯一结论依据。
  中文补充：AI 技术动态跟踪、大模型前沿、MCP/Agent 动态、一周 AI 圈进展、
  可靠消息甄别、传闻验证、技术信号去噪、专题深度追踪。
version: "1.0.0"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  cursor: { status: "native" }
  kimi: { status: "native" }
  gpt: { status: "bridge", limitations: ["需要手动保持来源追踪与格式纪律"] }
  minimax: { status: "bridge", limitations: ["长流程研究需人工约束输出结构"] }
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    input:
      type: string
      minLength: 1
    output:
      type: string
      minLength: 1
    model:
      type: string
      minLength: 1
    api_key:
      type: string
      minLength: 1
    format:
      type: string
      minLength: 1
  required:
  - input
output_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  description: Typed object envelope returned by the canonical core.py/run.py entrypoint; field-level refinements may narrow this baseline.
  properties:
    result: {}
    report_text:
      type: string
    output_file:
      type: string
runtime:
  allowed_tools:
  - filesystem.read
  - filesystem.write
  - llm.openai-compatible
  risk_level: medium
  side_effects:
  - external_provider_request
  - local_file_write
  approval_required: true
  network_access: restricted
---

# Lute LLM Tech Research

围绕 `Cursor`、`Claude Code`、`Claude Code Skills` 和相邻主题，做持续情报研究、信号去噪、交叉验证和实践导向总结。

## When to Use / 何时使用

- 需要查看最近 24 小时、7 天或自定义窗口内的新功能、新技巧、新工作流
- 需要追踪 `Cursor`、`Claude Code`、`Claude Code Skills` 的最新使用方法
- 需要延展到 `MCP`、`Agents`、`Rules`、`Workflows` 等相邻主题
- 需要把多来源信息整理成一份高信噪比 Markdown 报告
- 需要把“新闻/帖子/讨论”转成可立即尝试的实践建议
- 需要区分高置信信号、低置信传闻和待验证线索

## When Not to Use / 何时不该使用

- 只需要解释基础概念，不关心最近变化
- 只需要单一网站内容摘录，不需要交叉验证
- 任务核心是代码实现、调试或重构，而不是外部研究
- 用户没有要求时效性信息，也不需要实践建议

## Scope / 研究范围

默认核心主题：

- `Cursor`
- `Claude Code`
- `Claude Code Skills`

可扩展相邻主题：

- `MCP`
- `Agents`
- `Rules`
- `Workflows`
- 与上述主题强相关的官方生态变化

## Research Principles / 研究原则

1. 先确定研究窗口和目标输出
2. 优先一手来源，社区来源只做补充或佐证
3. 为每条关键信息保留可追溯证据
4. 去重后再总结，避免同一条消息多次计数
5. 发现冲突时保留分支，不要强行统一
6. 输出必须指向实践，而不是停留在资讯搬运

## Core Workflow / 核心流程

### Step 1: 明确研究任务

先确认这些最小上下文：

- 时间窗口：`24h / 7d / 本月 / 自定义`
- 输出类型：`日报 / 周报 / 专题深挖 / 跟踪更新`
- 主题范围：默认核心主题，必要时扩展到相邻主题
- 输出语言：默认中文

如果用户指定的时间窗口内没有足够的高置信更新，不要硬凑内容。先明确说明“该窗口内无明显高置信更新”，再降级补充更长窗口内最值得关注的变化，例如从 `24h` 回退到 `7d`。

### Step 2: 建立候选来源清单

优先扫描这些来源：

- 官方网站与官方文档
- 官方 GitHub 仓库、release、changelog、discussion
- 官方 X/Twitter 账号或核心维护者公开发言
- Reddit、高质量社区帖子
- 微信公众号或中文社区文章

默认把中文社区和公众号视为补充线索源，而不是主证据源。除非它们直接链接并准确转述官方一手材料，否则不要单独用来支撑关键结论。

详细来源优先级与打分规则见 `references/source-priority-and-scoring.md`。

### Step 3: 记录证据卡

为每条候选信息至少记录：

- `topic`
- `source_type`
- `publisher`
- `url`
- `published_at`
- `claim`
- `excerpt`
- `confidence`
- `why_it_matters`

证据不足时，明确标记为 `待验证`，不要包装成确定结论。

### Step 4: 去重、合并、处理冲突

先判断多条信息之间的关系：

- 同一事件的重复转述
- 同一主题的互补信息
- 互相矛盾的说法
- 只有单一低信源支持的传闻

处理规则见 `references/dedup-and-conflict-handling.md`。

### Step 5: 深度萃取

只保留这些高价值内容：

- 新的高效用法
- 真实可执行的工作流变化
- 能减少踩坑或返工的注意事项
- 值得立刻试验的配置、提示词、目录组织方式
- 会影响日常使用判断的政策、产品或接口变化

过滤掉这些低价值内容：

- 纯转述、无实操含义的新闻
- 重复社区搬运
- 无法溯源的截图和二手结论
- 与实际使用方式关系很弱的泛泛评论

### Step 6: 输出 Markdown 报告

报告必须使用实践导向结构，而不是简单罗列资讯。模板见 `references/report-template.md`。

默认至少包含：

- `Executive Summary`
- `High-Confidence Updates`
- `New Tactics Available Today`
- `Signals Worth Watching`
- `Risks / Caveats`
- `Suggested Experiments`
- `Source Log`

如果这是在 `under_review_skill/` 中进行的试跑，请把当天真正产出的学习型总结另存为 Markdown 到 `test/` 目录。文件名使用 `YYYY-MM-DD-序号.md`，例如 `2026-04-02-01.md`。同一天多次运行时，按 `01`、`02`、`03` 递增编号。

不要把评估报告、试跑诊断、逻辑复盘、触发问题分析或优化计划写进 `test/`。这些内容不属于学习型产物，不应占用 `test/` 目录。

### Step 7: 给出下一步动作

把研究结果转成 3-5 条具体动作，例如：

- 今天就能测试的设置或命令
- 适合放进现有 workflow 的新约定
- 需要持续观察的信号
- 明确值得验证的假设

## Output Requirements / 输出要求

- 使用 Markdown
- 结论先行
- 每个重要结论都附带来源
- 明确区分 `高置信 / 中置信 / 待验证`
- 每份报告至少给出 3 条可执行实践建议
- 不把传闻写成确定事实
- 如果目标时间窗口内高置信更新不足，明确说明并回退到更长时间窗口，不硬凑“最新动态”

## Report Quality Bar / 报告质量门槛

- 信息源可追溯
- 有去重，不重复计数
- 有冲突处理，不偷换结论
- 有实践建议，不只是搬运新闻
- 能回答“这件事对今天的使用方式有什么影响”

## References / 参考文件

- `references/source-priority-and-scoring.md` - 来源优先级与可信度评分
- `references/dedup-and-conflict-handling.md` - 去重、冲突、传闻处理
- `references/report-template.md` - Markdown 输出模板
- `examples/daily-report-example.md` - 目标报告样例
- `examples/eval-prompts.md` - 试跑提示词
- `test/README.md` - 每日学习总结的存档规则

## Definition of Done / 完成标准

- [ ] 已覆盖核心主题或用户指定主题
- [ ] 重要结论均有来源和链接
- [ ] 已区分高置信与待验证信息
- [ ] 至少产出 3 条可执行实践建议
- [ ] 报告不是简单资讯摘录
- [ ] 保留可复查的 Source Log
- [ ] 如果是试跑任务，实际总结内容已按日期编号存入 `test/`

## Methodology Audit / 方法论审计

### Skill Type

**Hybrid: Technique + Pattern + Reference**

- `Technique`：有明确研究流程和输出步骤
- `Pattern`：需要判断信息价值、可信度和实操意义
- `Reference`：需要稳定调用来源分级、模板和示例

### Competitive Moat / 竞争壁垒

- 不是泛化的“搜资料并总结”，而是强调一手来源优先、去重、冲突分支和实践导向
- 把“资讯研究”压缩成可重复执行的工作流，避免每天从零开始想结构
- 输出重点是“今天怎么用”，而不是“今天发生了什么”
