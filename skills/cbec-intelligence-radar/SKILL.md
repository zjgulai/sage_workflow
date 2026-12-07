---
name: cbec-intelligence-radar
description: |
  生成跨境电商领域 Claude Skills 每日/每周情报简报。按标准化流程搜索、分类、整理最新 Skills 动态。
  当用户提及"每日简报"、"情报雷达"、"Skills 动态"、"跨境电商新闻"、"今日最热 Skills"、
  "Claude Skills 情报"或需要收集 Claude Skills 在跨境电商领域的最新进展时使用。
  触发词：每日简报、情报雷达、Skills 动态、跨境电商新闻、今日最热 Skills、Claude Skills 情报。
version: "1.0.0"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge", limitations: ["Web search dependency may need manual execution"] }
  minimax: { status: "bridge", limitations: ["Chinese optimization needed for search keywords"] }
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    skills:
      type: array
      items:
        type: object
  required:
  - skills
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
  risk_level: low
  side_effects:
  - local_file_write
  approval_required: true
  network_access: denied
---

# 跨境电商情报雷达

本 Skill 的唯一职责：将跨境电商领域的 Claude Skills 最新动态，按标准化流程转化为结构化情报简报。

不负责通用跨境电商行业新闻（如平台政策、物流价格），也不替代深度研究报告。只回答一件事：

**过去 24-48 小时内，跨境电商领域的 Claude Skills 有哪些值得关注的动态。**

---

## 何时使用 / When to Use

- 需要生成每日或每周 Claude Skills 跨境电商情报简报
- 需要追踪特定岗位方向（销售运营 / 数据洞察 / 产品企划 / 品牌营销 / 供应链 / GTM）的最新 Skills 动态
- 需要了解"今日最热"Skills 及其热度原因
- 需要收集实战案例、风险提示或平台动态
- 需要为团队或社区输出结构化的情报摘要

## 何时不该使用 / When Not to Use

- 非 Claude Skills 相关的通用跨境电商新闻（如 Amazon 政策变更、物流价格调整）
- 非跨境电商领域的情报收集（如通用 AI 技术动态、其他行业）
- 需要深度分析报告而非速览简报
- 需要针对单一 Skill 的详细评测（使用 `lute-skills-eval`）
- 情报日期超过 7 天（动态已过时，建议重新搜索）

---

## 核心方法论：三层漏斗

不要先搜索再分类。先确定情报类型和覆盖范围，再按渠道优先级执行搜索，最后按岗位分类整理。

```
Layer 1: 需求确认 → 简报类型（日报/周报/专题）+ 岗位范围 + 日期
Layer 2: 分渠道搜索 → 按 P0→P4 优先级执行标准化搜索
Layer 3: 结构化输出 → 按 7 大板块填充，引用 output-template.md
```

---

## 标准工作流

### Step 1: 需求确认

确认以下 3 个参数：

| 参数 | 默认值 | 选项 |
|------|--------|------|
| 简报类型 | 日报 | 日报 / 周报 / 专题 |
| 岗位范围 | 6 大岗位全量 | 单岗位 / 多岗位 / 全量 |
| 日期范围 | 最近 24-48 小时 | 自定义（周报=7天，专题=自定） |

若用户未指定，使用默认值执行。

### Step 2: 分渠道搜索

按 `references/search-strategy.md` 执行标准化搜索。

**渠道优先级**：
1. **P0 GitHub** — Skills 发布主阵地，高价值仓库固定监控
2. **P1 中文社区** — 知乎 / 知无不言 / 53AI / 亿邦动力
3. **P2 国际社区** — Reddit / X / LinkedIn
4. **P3 平台** — ProductHunt / SkillsMP / OpenClaw Registry
5. **P4 视频** — YouTube / 播客（可选，时间充裕时执行）

**执行原则**：
- 每个渠道 1-2 轮广度搜索，覆盖关键词组合
- 对高价值来源进行页面深度提取
- 单渠道不超过 3 轮，避免信息过载
- 默认关注最近 7 天动态，周报扩展至 14 天

### Step 3: 信息提取与分类

按 `references/role-taxonomy.md` 的 6 大岗位分类：

| 岗位方向 | 核心职能关键词 |
|----------|---------------|
| 销售运营 | Listing、关键词、PPC、竞品监控、广告 |
| 数据洞察 | 选品、分析、评论、趋势、VOC |
| 产品企划 | 概念设计、Tech Pack、趋势、品类 |
| 品牌营销 | 文案、社媒、品牌声音、多语言、A+ |
| 供应链管理 | 库存、供应商、物流、FBA、关税 |
| GTM 市场推广 | ICP、外联、渠道、发布、差异化 |

**分类规则**：
- 单一归属优先：一个 Skill 原则上只归一个岗位
- 按核心价值判定，非按功能覆盖
- 无动态岗位明确标注"今日暂无"

### Step 4: 结构化整理

按 `references/output-template.md` 填充 7 大板块：

1. **Top 3 最热 Skills** — 按 `references/hot-skill-criteria.md` 评分选取
2. **GitHub Star 增长异常** — 统计增速异常的仓库
3. **岗位专项动态** — 按 6 大岗位分类整理
4. **实战案例速报** — 提取含"岗位+场景+Skill+问题+效率提升"的案例
5. **风险提示** — 安全事件、数据泄露、封号、Token 费用失控
6. **明日值得关注** — 基于当前动态的预判
7. **检索关键词存档** — 供人工复核

### Step 5: 输出与归档

1. 生成 Markdown 简报
2. 默认保存到 `drafts/analysis/skills-intelligence-daily-YYYYMMDD/cross-border-claude-skills-daily-YYYYMMDD.md`
3. 若用户确认该简报已经转为长期方法论或战略资产，再晋升到 `docs/knowledge/` 或其他正式目录
4. `core_skills_library/` 仅作为既有核心资料和历史输入源读取，不再作为新日报默认落盘位置
5. 向用户汇报关键发现（Top 3 最热 Skills + 岗位动态摘要 + 风险提示）

---

## "今日最热"判定

按 `references/hot-skill-criteria.md` 的 5 维度评分：

| 维度 | 说明 | 分值 |
|------|------|------|
| D1 版本更新 | 近 3 天发布新版本或重大更新 | +5 |
| D2 Star 增速 | 日增 > 平均 2 倍或绝对值异常 | +4 |
| D3 社区热度 | 3+ 平台出现相关讨论 | +3 |
| D4 实战案例 | 有可量化的效率提升案例 | +3 |
| D5 平台榜单 | ProductHunt / SkillsMP 上榜 | +3 |

**排除项**：老仓库自然增长、无更新的静默仓库、非 Skills 类工具。

最终选择由评分 + 人工判断共同决定。

---

## 输出格式

### 文件命名

```
cross-border-claude-skills-daily-YYYYMMDD.md       # 日报草稿
cross-border-claude-skills-weekly-YYYYMMDD.md      # 周报草稿
cross-border-claude-skills-strategy-stable.md      # 已确认的长期战略资产
```

### 落盘位置

```
drafts/analysis/skills-intelligence-daily-YYYYMMDD/
```

### 元信息要求

每份简报必须包含：日期、简报类型、数据来源列表、检索关键词存档、局限性说明。

---

## 常见错误

| 错误 | 为什么错 |
|------|---------|
| 搜索渠道单一 | 只搜 GitHub 会遗漏中文社区和平台动态 |
| 分类标准漂移 | 同一 Skill 今日归 A 岗位，明日归 B 岗位，导致可比性丧失 |
| 强行填充无动态岗位 | "今日暂无"比强行找低价值动态更诚实 |
| 忽略风险提示 | 安全事件和封号案例是情报价值的重要组成部分 |
| 不存档检索关键词 | 无法人工复核信息来源，降低简报可信度 |
| 超过 7 天仍使用旧简报 | Skills 生态变化快，超过 7 天的动态已失去时效价值 |

---

## 速查手册

**先确认需求，再执行搜索。**

**先按渠道优先级，再按关键词组合。**

**先分类整理，再填充模板。**

**无动态就标"暂无"，不强行填充。**

---

## 依赖 / Dependencies

- `references/search-strategy.md` — 分渠道搜索策略
- `references/role-taxonomy.md` — 6 大岗位分类体系
- `references/output-template.md` — 完整输出模板
- `references/hot-skill-criteria.md` — "今日最热"判定标准

---

## 版本历史 / Changelog

### v1.0.0 (2026-05-27)
- 初始版本
- 基于 2026-04-03 至 2026-05-26 期间 12+ 次手动简报执行经验固化
- 三层漏斗方法论：需求确认 → 分渠道搜索 → 结构化输出
- 6 大岗位分类体系（销售运营 / 数据洞察 / 产品企划 / 品牌营销 / 供应链 / GTM）

---

**版本**: 1.0.0 | **Schema 版本**: 1.1.0 | **类型**: Technique
