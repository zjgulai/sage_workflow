---
title: 阶段性汇报深度价值分析工作流
doc_type: workflow
module: stage-reporting
topic: project-value-analysis
status: stable
created: 2026-06-02
updated: 2026-06-02
owner: self
source: human+ai
---

# 阶段性汇报深度价值分析工作流

## 1. 工作流定位

本工作流用于把当前项目阶段性状态转化为可汇报、可复核、可继续执行的管理层材料。

它不是普通总结模板，而是一套从项目识别、用户场景、问题机会、数据指标、功能设计、价值解析、路线图、PPT 到视频的闭环流程。适用于本仓库后续每次阶段性汇报、产品复盘、路线图评审、试点复盘和对外演示准备。

## 2. 触发条件

出现以下任一情况，启动本工作流：

- 用户要求“阶段性汇报”“项目价值分析”“完整分析”“PPT 和视频”。
- 项目完成一个阶段性里程碑，需要面向产品、业务、研发、设计、运营或管理层解释价值。
- 代码、文档、Skill、工作流或产品原型已经发生实质变化，需要重新同步当前状态。
- 需要把一次性分析沉淀为可交付材料，而不是停留在聊天记录。

## 3. 输入边界

启动前必须先确认输入来源，不允许直接套模板。

| 输入类型 | 处理规则 |
|---|---|
| 当前仓库代码 | 读取 README、docs、src、tests、layout、skills 等真实资产 |
| 项目文档 | 优先使用 stable 文档；draft 只能作为假设来源 |
| 用户补充资料 | 标注为 human source，记录来源和可信度 |
| 业务数据 | 有真实数据则分析；没有真实数据则只设计指标体系和采集方案 |
| 竞品信息 | 未联网核验时只做替代方案类别分析，不声称最新功能 |
| 原型文案 | 只能作为产品意图，不得当作真实业务结果 |

## 4. 目录与产物约定

阶段性汇报输出默认进入：

```text
drafts/analysis/{project-slug}-value-design-analysis-{YYYYMMDD}/
├─ 00-readme.md
├─ project-value-design-analysis-draft-{YYYYMMDD}.md
├─ tables/
│  ├─ source-index.csv
│  ├─ user-personas.csv
│  ├─ problem-opportunity-list.csv
│  ├─ data-metrics-framework.csv
│  ├─ alternative-analysis.csv
│  ├─ feature-priority-matrix.csv
│  ├─ value-scorecard.csv
│  └─ roadmap.csv
├─ presentation/
│  └─ ppt-page-outline-draft-{YYYYMMDD}.md
├─ video/
│  └─ product-value-video-script-60-90s-draft-{YYYYMMDD}.md
└─ deliverables/
   ├─ {project-slug}-value-deck-{YYYYMMDD}.pptx
   ├─ {project-slug}-value-video-{YYYYMMDD}.mp4
   └─ previews/
      └─ {project-slug}-video-preview-{YYYYMMDD}.png
```

该目录属于草稿分析区。只有当用户明确要求将某份报告转为长期规范，才迁入 `docs/`。

## 5. 插件与工具分工

| 能力 | 用途 | 硬性限制 |
|---|---|---|
| Spreadsheets | 生成资料索引、用户画像、竞品分析、功能优先级、价值评分、路线图表格 | 没有数据时只输出指标体系，不编造数值 |
| Presentations | 生成实际 PPTX，而不只是页面大纲 | PPT 必须有 claim、proof object、视觉系统和质量门槛 |
| HyperFrames | 生成实际 MP4 产品价值视频 | 视频必须忠于分析，不得夸大未实现能力 |
| Windsor.ai 或数据插件 | 分析已有业务数据 | 仅在真实数据可用时使用 |
| Browser / Chrome | 校验前端页面、截图或演示素材 | 需要明确本地或线上目标 |
| Shell / tests | 校验仓库状态、统计资产、运行测试 | 不把旧文档或记忆当当前事实 |

## 6. 标准执行阶段

### 阶段 0：建立事实边界

目标：先区分事实、推断、假设和未知。

必须完成：

- 读取当前仓库入口文档、产品文档、架构文档、核心代码、测试、结构化索引。
- 输出 `source-index.csv`，每条资料记录来源、可用事实、可信度和验证方式。
- 输出事实 / 推断 / 假设 / 未知信息表。
- 明确哪些信息来自真实代码，哪些只是产品意图。

质量门槛：

- 不使用未验证的旧结论。
- 不把原型指标当真实业务数据。
- 每个关键判断必须可追溯到文件、数据、用户输入或明确假设。

### 阶段 1：项目一句话定义

目标：用一句话定义当前项目的真实定位。

输出要求：

- 一句话说明项目面向谁、解决什么问题、通过什么机制创造价值。
- 避免“AI 赋能”“智能化平台”等空泛表述。
- 如项目仍在原型阶段，必须写明阶段状态。

质量门槛：

- 一句话定义必须能被后续 PPT 首页直接使用。
- 不能只复述仓库名或功能列表。

### 阶段 2：目标用户与用户任务链

目标：先分析用户和场景，再设计功能。

必须输出：

- `user-personas.csv`
- 每类用户的核心任务、任务链、当前痛点、期望结果、核心功能、成功指标、可信度和依据。

任务链格式：

```text
触发信号 -> 判断动作 -> 输入资料 -> 系统工作流 -> 输出结果 -> 后续行动
```

质量门槛：

- 每个用户必须有具体任务，而不是泛泛角色名。
- 每条任务链必须能映射到产品功能或验证计划。

### 阶段 3：核心痛点与机会清单

目标：从任务链中提取真正值得做的产品机会。

必须输出：

- `problem-opportunity-list.csv`
- 问题、受影响用户、机会、现有证据、可信度、验证方式。

质量门槛：

- 痛点必须来自用户任务链或当前项目证据。
- 机会必须能对应后续功能，不允许只写价值口号。

### 阶段 4：数据指标体系或数据洞察

目标：有数据就分析数据；没数据就设计采集体系。

必须输出：

- `data-metrics-framework.csv`
- 北极星指标、激活指标、输入质量指标、报告价值指标、业务结果指标、商业指标、数据质量指标、治理指标。

规则：

- 有真实数据：分析趋势、异常、样本量、可信度和限制。
- 无真实数据：只输出指标定义、采集方式、当前状态和 owner。

质量门槛：

- 不编造 GMV、转化率、ROI、ACOS、库存、留存等经营数据。
- 每个指标必须说明为什么重要、如何采集、当前是否已实现。

### 阶段 5：竞品与替代方案分析

目标：解释用户现在如何替代本项目，而不是强行列品牌。

必须输出：

- `alternative-analysis.csv`
- 替代方案类别、用户使用目的、优势、相对本项目短板、可信度、验证方式。

质量门槛：

- 如果没有实时联网或明确资料，不声称竞品最新功能。
- 重点分析替代路径，不做空泛竞品罗列。

### 阶段 6：产品功能架构

目标：把机会转成系统架构和功能边界。

必须输出：

- Experience layer：用户入口、页面、报告、演示体验。
- Application layer：路由、编排、校验、生成、状态管理。
- Data layer：源数据、索引、元数据、遥测。
- Execution layer：执行器、队列、外部连接器、不可用状态。

质量门槛：

- 不画泛化架构盒子，每一层必须有项目特定标签。
- 必须说明当前已实现、未实现、不可宣称的能力。

### 阶段 7：功能优先级矩阵

目标：用统一公式决定下一步做什么。

必须输出：

- `feature-priority-matrix.csv`

评分公式：

```text
功能优先级 =
用户痛点强度 × 使用频率 × 用户价值 × 商业价值 × 可验证性 ÷ 实现复杂度
```

每个功能必须包含：

- 用户
- 场景
- 痛点强度
- 使用频率
- 用户价值
- 商业价值
- 可验证性
- 实现复杂度
- 优先级分数
- 依据
- 验证指标

质量门槛：

- 功能必须对应明确用户、场景、痛点、价值和衡量指标。
- 高分功能必须能进入路线图，不允许停留在表格。

### 阶段 8：路线图与行动计划

目标：把功能优先级转成可执行阶段计划。

必须输出：

- `roadmap.csv`
- MVP / V1 / V2 / Scale 路线图。
- 30 / 60 / 90 天行动计划。
- 每阶段目标、范围、退出标准、主要风险。

质量门槛：

- 每阶段必须有验收标准。
- 不允许在 MVP 中承诺未验证的大规模自动化。

### 阶段 9：价值解析

目标：面向不同受众解释为什么值得继续投入。

必须输出：

- `value-scorecard.csv`

五类价值：

- 用户价值
- 业务价值
- 商业价值
- 战略价值
- 数据价值

每类价值必须包含：

- 价值陈述
- 主要受益人
- 衡量方式
- 当前证据
- 可信度

质量门槛：

- 价值必须可量化或可验证。
- 商业价值如果没有收入数据，只能写商业验证路径。

### 阶段 10：风险与验证计划

目标：提前暴露不确定性，避免汇报变成单向乐观叙事。

必须输出：

- 用户需求风险
- 路由信任风险
- 报告可执行性风险
- 数据质量风险
- 外部 API / 连接器复杂度风险
- 商业化过早风险

每个风险必须包含：

- 风险描述
- 触发条件
- 验证方式
- 降低风险的 MVP gate
- 暂停或转向条件

质量门槛：

- 风险必须能被验证，而不是泛泛“需要更多调研”。
- 不得弱化关键未知信息。

### 阶段 11：汇报结构

目标：生成管理层可读的 PPT 页面级大纲。

必须输出：

- `presentation/ppt-page-outline-draft-{YYYYMMDD}.md`

标准 15 页结构：

| 页码 | 页面 | 目的 |
|---:|---|---|
| 1 | 项目一句话定义 | 建立主题和决策语境 |
| 2 | 当前事实底座 | 证明不是空想 |
| 3 | 用户任务链 | 证明需求来源 |
| 4 | 业务闭环 | 定义产品边界 |
| 5 | 痛点与机会 | 解释为什么要做 |
| 6 | 当前实现状态 | 区分已完成和缺口 |
| 7 | 产品功能架构 | 展示系统设计 |
| 8 | MVP 范围 | 防止过度承诺 |
| 9 | 功能优先级矩阵 | 解释下一步排序 |
| 10 | 数据指标体系 | 说明如何验证 |
| 11 | 竞品与替代方案 | 说明差异化 |
| 12 | 五类价值解析 | 面向多角色解释收益 |
| 13 | 30 / 60 / 90 路线图 | 给出执行路径 |
| 14 | 风险与验证计划 | 管理不确定性 |
| 15 | 决策请求 | 明确下一步需要什么 |

质量门槛：

- 每页必须有一个 claim。
- 每页必须有一个 proof object。
- PPT 大纲必须忠于前面分析，不新增未经验证的结论。

### 阶段 12：实际 PPTX 生成

目标：输出可编辑的 PowerPoint 文件。

必须输出：

- `deliverables/{project-slug}-value-deck-{YYYYMMDD}.pptx`

质量门槛：

- 视觉系统必须与项目领域匹配。
- 每页有 claim、proof object、清晰层级。
- 不使用通用 SaaS 白底卡片模板。
- 不把虚构指标做成图表。
- 输出后校验 PPTX 文件类型和页数。

### 阶段 13：视频脚本与实际 MP4

目标：输出 60-90 秒产品价值视频，而不是只写脚本。

必须输出：

- `video/product-value-video-script-60-90s-draft-{YYYYMMDD}.md`
- `deliverables/{project-slug}-value-video-{YYYYMMDD}.mp4`
- `deliverables/previews/{project-slug}-video-preview-{YYYYMMDD}.png`

视频结构：

| 时间段 | 内容 |
|---|---|
| 0-7s | 问题开场 |
| 7-15s | 当前事实底座 |
| 15-25s | 用户目标到路由 |
| 25-37s | 可解释工作流 |
| 37-49s | 技能清单 / 功能卡 |
| 49-61s | 报告与行动 |
| 61-72s | 业务闭环 |
| 72-82s | 路线图 |
| 82-90s | 价值主张和下一步 |

质量门槛：

- 视频文案必须忠于报告和 PPT。
- 不宣称未实现自动化。
- 需要通过 lint、validate、layout inspect。
- 输出后校验分辨率、帧率、时长和预览帧。

## 7. 质量自检清单

最终交付前必须逐项检查：

- 是否区分事实、推断、假设、未知？
- 是否避免编造业务数据？
- 每个功能是否对应用户、场景、痛点、价值和指标？
- 价值是否可量化或可验证？
- 是否给出验证计划和暂停条件？
- PPT 是否忠于报告？
- 视频是否忠于报告和 PPT？
- 输出文件是否进入正确目录？
- Markdown 是否有元信息头？
- CSV 是否可解析？
- PPTX 是否可打开且页数正确？
- MP4 是否存在且参数正确？
- `git diff --check` 是否通过？

## 8. 执行节奏

默认分三轮执行，用户连续说“继续下一步”时按顺序推进。

### 第一轮：分析底座

输出：

- source index
- facts / inference / assumptions / unknowns
- user personas
- problem opportunity list
- data metrics framework

停止点：

- 如果事实来源不足，先补查项目文件。
- 如果需要真实业务数据但项目没有数据，明确转为指标设计。

### 第二轮：产品与价值

输出：

- alternative analysis
- product function architecture
- feature priority matrix
- roadmap
- value scorecard
- risks and validation plan
- 30 / 60 / 90 action plan

停止点：

- 如果功能无法映射真实痛点，返回阶段 2-3 修正。

### 第三轮：汇报交付

输出：

- PPT 页面级大纲
- 实际 PPTX
- 视频脚本
- 实际 MP4
- 预览帧
- 交付物索引和校验记录

停止点：

- 如果 PPT 或视频检查不通过，先修复，不交付半成品。

## 9. 反模式

禁止以下做法：

- 直接生成 PPT，不做事实边界。
- 把“项目愿景”当“当前事实”。
- 没有真实数据却生成增长率、收入、留存、ACOS 改善等数字。
- 只输出页面大纲，不生成实际 PPTX。
- 只输出视频脚本，不生成实际 MP4。
- 竞品未核验却写“最新功能对比”。
- 为了一次汇报在根目录堆临时文件。
- 创建 `final.pptx`、`video-final.mp4`、`最新版.md` 这类模糊文件名。

## 10. 最小命令与校验建议

生成交付物后至少执行：

```bash
git diff --check
file drafts/analysis/{run-dir}/deliverables/*.pptx
file drafts/analysis/{run-dir}/deliverables/*.mp4
ffprobe -v error -select_streams v:0 -show_entries stream=width,height,r_frame_rate,duration,nb_frames -of default=noprint_wrappers=1 drafts/analysis/{run-dir}/deliverables/{video}.mp4
```

CSV 校验：

```bash
python3 - <<'PY'
import csv
from pathlib import Path
for path in Path("drafts/analysis/{run-dir}/tables").glob("*.csv"):
    with path.open(newline="", encoding="utf-8") as f:
        list(csv.reader(f))
    print(path, "ok")
PY
```

## 11. 成功标准

一次阶段性汇报工作流只有在以下条件全部满足时才算完成：

- 分析报告覆盖项目识别、用户场景、问题机会、数据指标、竞品替代、功能架构、优先级、路线图、价值、风险、行动计划。
- 表格产物能支撑管理层、产品、研发、设计、运营不同角色阅读。
- PPTX 是实际文件，不是大纲。
- MP4 是实际文件，不是脚本。
- 所有核心结论有依据、可信度和验证方式。
- 所有未知信息被显式标注。
- 输出目录清晰，根目录无污染。
