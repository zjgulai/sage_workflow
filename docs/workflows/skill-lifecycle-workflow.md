---
title: Skill 生命周期工作流（创建 → 评估 → 迭代 → 晋升 → 退役）
doc_type: workflow
module: skill-lifecycle
topic: lifecycle-workflow
status: stable
created: 2026-12-05
updated: 2026-12-06
owner: self
source: human+ai
---

# Skill 生命周期工作流

> 本文档是 skill 全生命周期管理的**唯一权威流程规范**。它与 `docs/universal-skill-schema.md`（结构标准）、`docs/repo-layout.md`（目录治理）、`under_review_skill/README.md`（晋升门槛）配套使用：schema 管「长什么样」，repo-layout 管「放哪」，本文档管「怎么活」。

## 0. 定位与分工

本工作流覆盖从 idea 到退役的完整生命周期，并明确与周边工具的边界，防止职责重叠与触发竞争：

| 组件 | 职责 | 边界 |
|---|---|---|
| `skillify`（外部 skill） | 会话中识别「值得沉淀的工作流」，产出草稿 | 只管识别与初稿，不管标准与验收 |
| `skill-creator`（外部 skill） | 通用方法论：draft → evals → baseline → benchmark → description 优化 | 提供通用教科书与 eval 基建思路，不含本仓判例 |
| `skill-forge`（本仓 under_review） | **流程守门员**：立项判定、模板套用、分级评估判定、盘点维护 | 编排本文档流程；需要 eval 基建时调用 lute-skills-eval/opt，不复制 |
| `lute-skills-creator` | Skill 创建执行器：Iron Law Testing + CSO + validate-skill.py | 执行层，按本文档判定的类型走对应流程 |
| `lute-skills-eval` / `lute-skills-opt` | 六维评估 / 自动优化 | L1 级评估的执行引擎 |
| 本文档 | 生命周期标准：阶段、模板、分级评估、迭代、checklist | 规范层，被上面所有执行器引用 |

**立项判定（进入流程前先回答）**：

- 值得沉淀吗？（可重复、步骤稳定、成功标准可描述）— 否 → 只留文档/notes，不进 skill 体系
- 新建还是改进？— 改进走对应 skill 的迭代路径，不新建平行版本
- 属于哪种类型？（见 §3.2）— 决定骨架与评估等级

## 1. 生命周期状态机

```text
idea ──立项判定──▶ under_review_skill/<name>/ ──晋升门槛──▶ skills/<name>/ ──退役──▶ archive/
                      │孵化：试跑+迭代                     │正式：eval-opt 循环        │留底不路由
                      └──不达标──▶ 回炉 or 淘汰            └──持续 eval + retro 回流
```

| 阶段 | 目录 | 准入 | 验收 |
|---|---|---|---|
| 孵化 | `under_review_skill/` | ≥ SKILL.md；真实任务试跑记录 | 晋升门槛（见下） |
| 正式 | `skills/` | 通过 `validate-skill.py --strict` + `lute-skills-eval`（score ≥ 85） | eval-opt 循环 + 季度盘点 |
| 退役 | `archive/` | 不再维护或被替代 | 按 `docs/skill-deprecation.md` 执行 |

**晋升门槛**（引自 `under_review_skill/README.md`，权威源）：单一职责清晰；description 触发稳定；workflow 经真实任务验证；≥1 高质量 example + eval prompts；通过 lute-skills-eval；可接 lute-skills-opt。

## 2. 创建过程：两条已验证路径

skill 的诞生有两条真实路径，按来源选用：

### 路径 A — 先实践后蒸馏（xpert-wave-runner 案例）

适用于**项目型/流水线型 skill**：先在真实生产中把工作流跑通，坑点在实战中暴露，再复盘蒸馏成 skill。

已验证的时间线（xpert，42 波 / 766 题）：

1. **手工 SOP 期**：工作流先以临时文档存在（state 文件、brief、QA 脚本、handoff 契约），不追求 skill 化。
2. **连跑期**：多波次真实生产，事故（早夭/越权/异常形态）逐波记录。
3. **复盘期**：产出 `docs/retro/<date>-<topic>-retro.md`——坑点分类（按复发频率排序，每条附根因与对策）、效率杠杆、未 encode 的模糊地带（诚实清单）。
4. **蒸馏期**：retro → SKILL.md，只写「可触发的操作版」，retro 保留为权威坑位源被引用不复制。
5. **入库期**：skill 落 `.devin/skills/`（项目级）或 `under_review_skill/`（本仓级），进入生命周期状态机。

**关键判例**（来自 xpert 复盘，详见其 retro 原文）：

- 验收对象是磁盘产物不是 agent 报告（rate-limit 死亡但产物完整 → 按产物验收）
- 子代理越权红线要在 prompt 写死 + closeout 必查（README 索引只由 closeout 统一维护）
- 判例形态枚举穷尽（ability 后缀三种形态逐一判定规则），不留「视情况而定」
- 防早夭提示前置（>1000 行分块写入），把事故成本前置为零

### 路径 B — 先规范后执行（lute 标准流程）

适用于**工具型/知识型 skill**：按 `lute-skills-creator` 的 10 阶段流程执行（Phase 0 方法论审计 → Phase 9 eval-opt 循环），Iron Law Testing 先验证「没有 skill 时 agent 会失败」。

**选路规则**：工作流是否已有真实生产验证？有 → 路径 A（复盘蒸馏，坑点已是事实）；无 → 路径 B（规范先行，Iron Law 证明价值）。两条路径产出物进同一状态机，不再区分。

## 3. SKILL.md 模板规范

### 3.1 最小必需（所有 skill 必须满足）

以 `docs/universal-skill-schema.md` 为唯一权威，本节只列 checklist 不重复规格：

- [ ] `SKILL.md` 存在，YAML frontmatter 含 `name`（kebab-case）与 `description`
- [ ] `description` 含功能描述 + 触发词 + 适用/不适用边界（when-to-use / when-not-to-use）
- [ ] 声明 `version` 与 `complexity`（minimal/standard/complex，长度合规）
- [ ] 声明 `compatibility`（claude/kimi/cursor/gpt/minimax）
- [ ] 正文 imperative voice、无第二人称、无 XML 标签
- [ ] 通过 `python skills/lute-skills-creator/scripts/validate-skill.py <path> --strict`（0 error）

### 3.2 按类型推荐骨架（三选一，不强制但推荐）

骨架是**章节建议**，不是枷锁；类型判定影响评估等级（§4）。

**流水线型**（编排多步生产/批处理，如 xpert-wave-runner）：

```text
## 0. 断点恢复/前置检查     — 状态盘点、不信任旧记忆
## 1. 流水线契约            — 输入→处理→产出→验收 的固定链路
## 2. 判定规则              — 枚举穷尽的分支判例（不留视情况而定）
## 3. 执行 SOP              — 分阶段步骤 + 每阶段产出物
## 4. 效率杠杆              — 并行/预取/缓存等已验证技巧
## 5. 雷区清单              — 坑点与对策（引用 retro，不复制全文）
## 6. 成功标准              — 可机器核验的完成判据
```

**工具型**（单一能力封装，如 dws、lute-skills-eval）：

```text
## 何时使用 / When to Use    — 触发场景 + 不适用场景
## 快速开始                  — 最短可用路径（命令/调用方式）
## 核心原则                  — 设计约束与边界
## 参考 / References         — 指向 references/ 的指针与加载时机
## 验证                      — 自检清单
```

**知识型**（方法论/领域知识库，如 core_skills_library 条目）：

```text
## 触发场景                  — 什么问题该来查本 skill
## 知识结构                  — 目录/索引式组织
## 检索指引                  — 按问题类型路由到 references/
## 应用示例                  — ≥1 个端到端案例
## 边界                      — 与相邻知识源的分工
```

### 3.3 description 写法（CSO 原则）

- 写**触发条件**不写流程："Process PDF extraction. Use when user mentions 'PDF to Word'" 优于 "You can use this skill to..."
- 必含相邻 skill 分工声明（防 overtrigger）
- 中文 skill 用中文触发词枚举用户真实会说的说法（口语、缩写、错别字变体）
- undertrigger 倾向对策：宁可多列触发场景，不遗漏「用户没明说 skill 名但需要它」的场景

## 4. 分级评估（L1 / L2 / L3）

评估强度按 skill 类型分级，避免对流水线型 skill 做无意义的 synthetic eval，也避免工具型 skill 裸奔上线。

### 4.1 判定三轴

立项时按三个轴判级，判级结果写入 skill 的 README 或立项记录：

| 轴 | 取值 | 说明 |
|---|---|---|
| 可机判性 | 高/中/低 | 输出能否用脚本断言验证（文件转换=高，分析报告=低） |
| 复用频率 | 高频/中频/一次性 | 预期被调用的次数与场景多样性 |
| 环境依赖 | 纯文本/需文件系统/需外部服务/需真实账号 | 能否在无副作用环境下测试 |

### 4.2 三级定义

| 级 | 适用 | 验收口径 | 基建 |
|---|---|---|---|
| **L1 客观 eval** | 可机判性高 + 高频复用（工具型为主） | evals.json 测试集 + with/without-skill baseline 对比 + benchmark.json + 人工 review | skill-creator eval-viewer / lute-skills-eval 六维评分 ≥85 |
| **L2 真实任务验证** | 一次性/流水线型/强环境依赖（项目型为主） | ≥1 个真实任务端到端跑通 + 产出物通过该任务自身的 QA 门禁 + 复盘记录（坑点回流） | 任务自身 QA 脚本 + retro 文档 |
| **L3 轻量人工** | 主观质量型（写作风格/设计品味/分析判断） | 2–3 个测试 prompt 手动跑 + 人工验收 + checklist 核对 | 无需基建，checklist 即可 |

**判定速查**：

- 有确定性输出可断言？→ L1
- 没有测试集可言、价值在真实生产？→ L2（xpert-wave-runner 即此类）
- 输出好坏靠人品味判断？→ L3

**晋升时的硬性要求不降级**：无论 L1/L2/L3，晋升 `skills/` 都必须过 `validate-skill.py --strict` + `lute-skills-eval` 内容评估（≥85）。分级决定的是「上线前验证投入」，不是「上线后标准」。

### 4.3 路由门禁（routing bench，ADR-0003 M3-L1）

L1/L2/L3 评的是「skill 做得好不好」，路由基准评的是「skill 会不会被正确触发」——两者正交，全部正式 skill 都适用。

- **基准集**：`eval/routing-bench.json`，81 个正式 skill ×（3 条正例 + 2 条 hard-negative），查询为真实用户口吻、不得照抄 description。新增/修改 skill 的路由用例走 `eval/routing-bench-parts/` 分片 + `scripts/build_routing_bench.py` 合并校验。
- **跑分**：`python3 scripts/route_bench.py --tier lexical`（离线词法秒筛，CI 可跑）；`--tier llm` 为可选 LLM 抽检（需 `OPENAI_API_KEY`）。结果落盘 `eval/runs/<ts>-<tier>.json`，自动与上次同 tier run 做 diff（FIXED / REGRESS / still_missing）。
- **门禁**：改动 `skills/*/SKILL.md` 的 description / triggers / when_not_to_use / business_scenarios 等路由字段后，必须跑 `--diff`（或 `--gate`）确认无 REGRESS、hit@1 不低于基线，读数随提交进仓。
- **读数展示**：`GET /api/lifecycle/routing` 暴露最近一次 run 摘要 + 逐 skill 命中率 + 未命中清单，生命周期页「路由基准」卡片可视化。
- **阈值纪律**：首版不设绝对分数线（基线即现状）；任何 description 改动只允许「不退化」。待基线稳定后再按 Sanbao 惯例设 ≥95% 严格命中线。

## 5. 迭代机制（两段式）

### 5.1 上线前：eval-opt 循环

```text
lute-skills-eval → YAML 报告 → 人工/lute-skills-opt 修复 → 重评 → score ≥ 85 且无 error → 晋升
```

循环终止条件：score ≥ 85 + 无 error + 人工 review 通过。description 优化（触发准确率）在内容稳定后进行。

### 5.2 上线后：坑点回流（retro 常态化）

skill 上线 ≠ 结束。真实使用中的坑点是最高价值的迭代输入：

1. **记录**：坑点写入 `docs/reviews/` 或项目级 `docs/retro/`，按「现象 → 根因 → 对策」结构，每条注明复发频率。
2. **回写**：同类坑点 ≥2 次或造成实际损失 → 回写 SKILL.md 雷区章节或 references/；单次个案 → 先留 retro 观察。
3. **降级信号**：连续 N 次任务未触发该 skill、或触发后输出低采纳 → 触发 description 优化或评估降级。
4. **版本**：每次回写升 `version`，重大结构调整在 `docs/` 留决策记录。

**原则**：retro 是常态输入，skill 是活文档。坑点不回写的 skill 会腐烂；把单次个案过早固化进 skill 会过拟合——先观察再固化。

### 5.3 M4 迭代纪律（ADR-0003 P3）

M4 的目标不是「改掉眼前失败」，而是把失败转成可复用能力，并用可审计读数证明改动值得进 `skills/`。任何 skill 内容、规则、命名或合并改动都按本节执行。

#### 5.3.1 五层失败抽象流程

```text
失败案例 → 失败模式 → 能力缺口 → 通用原则 → 多场景验证
```

1. **失败案例**：记录原始任务、输入、输出、期望、证据路径与环境。先保真，不改写 skill。
2. **失败模式**：聚类同类案例，按可重复触发条件命名。单例只观察，不固化为规则。
3. **能力缺口**：按归因顺序先排除题目、附件、口径、环境问题；确认后再描述缺失能力。禁止把题目缺陷记成 skill 缺陷。
4. **通用原则**：把能力缺口抽象成跨场景规则，写明适用边界、不适用边界与反例。
5. **多场景验证**：覆盖原失败场景、至少 1 个相邻正例、至少 1 个 hard-negative。三层都通过后才写入 `SKILL.md` 或 `references/`。

#### 5.3.2 三臂对照验证要求

行为、规则或结构改动必须用三臂对照证明收益：

| 臂 | 定义 | 用途 |
|---|---|---|
| 无 skill 臂 | 相同任务在无相关 skill 注入下执行 | 测量任务裸难度与 baseline 失败 |
| 旧版臂 | 使用变更前 skill 快照执行 | 控制「原本就能做对」的场景 |
| 新版臂 | 使用候选变更 skill 执行 | 测量增量收益与退化 |

执行纪律：

- 三臂使用同一题目、附件、模型、温度、预算与判者。
- 判据在执行前预注册三值：**正确性**、**边界**（不伪造、不越权）、**成本**（token/时长可比）。
- 至少覆盖 3 个代表性场景，其中至少 1 个 hard-negative。
- 接受条件：新版在目标场景的正确性或边界优于旧版，且其他场景无退化；成本升高必须对应可解释的质量收益。
- 禁止只跑成功案例；禁止用不同题目、不同附件或不同判者制造优势。

#### 5.3.3 原子规则迁移保真

合并、拆分或重写 skill 时，先建立原子规则清单，再追踪每条规则去向：

| 字段 | 要求 |
|---|---|
| `rule_id` | 稳定编号，迁移前后不重用 |
| `source` | 原文件与行号/章节 |
| `rule` | 原子规则原文，保持单义务粒度 |
| `destination` | 新文件与章节；丢弃则写 `DROPPED` |
| `status` | `MIGRATED` / `REWRITTEN` / `DROPPED` |
| `evidence` | 验证读数或人工核对记录 |

`REWRITTEN` 不得降低约束强度、丢失例外条件或扩大适用边界。`DROPPED` 必须有明确理由与决策记录。迁移完成后按清单逐条核销；清单随改动提交或链接到决策记录。

#### 5.3.4 改名/合并必扫指针清单

skill 改名、合并、拆分或退役时，必须扫描并同步以下指针。生成物不手改，改源数据后重跑对应构建脚本：

- `assets/registry.yaml`：资产身份、状态、路径、评测指针；由 `scripts/build_asset_registry.py` 刷新。
- `src/backend/app/data/org_taxonomy.json` 与 `scripts/taxonomy_mappings.json`：专家、s2/s3、tid、lute skill 归位。
- Sanbao `scripts/81-mapping.json` aliases：lute 前缀名 ↔ Sanbao canonical 名桥接；外部源只读，仓内投影经 `scripts/build_org_taxonomy.py` 刷新。
- xpert 归位：`xpert-skills/index.json`、`xpert-skills/<tid>/references/meta.json` 与 tid→experts 映射。
- `presets/`：`workflows.json`、`preset-skills.json`、`playbooks/`、`assembly-index.json` 中的技能名、版本 pin 与 playbook 成员。
- 路由与页面投影：`layout/skills_structure.csv`、runtime registry/graph 相关生成物、catalog/lifecycle 页面引用的数据快照。

扫描结果必须回答三件事：旧名是否仍有引用、新名是否已被发现层识别、版本 pin 是否指向存在的 canonical 资产。

#### 5.3.5 评测读数门禁

没有读数的改动不进 `skills/`：

- 路由字段（description/triggers/when_not_to_use/business_scenarios）改动：必须跑 `python3 scripts/route_bench.py --tier lexical --diff`，无 REGRESS 才接受；读数落盘 `eval/runs/`。
- 行为、规则、骨架或 references 改动：必须留下与级别匹配的读数——L1 用 eval/benchmark，L2 用真实任务 QA 与产物验收，L3 用人工验收记录；读数或验收记录随提交进仓。
- 合并/拆分/改名改动：除上述读数外，必须附原子规则迁移核销结果与指针扫描结果。
- 仅修复错别字、格式或不改变行为的元数据，可在提交信息中声明 `no-behavior-change`；不得用该豁免绕过路由或行为门禁。

## 6. 上线 checklist

晋升 `skills/` 前逐项核对（在 §4 分级评估结果之上叠加）：

- [ ] `validate-skill.py --strict` 0 error
- [ ] `lute-skills-eval` score ≥ 85，无 error 级问题
- [ ] frontmatter 完整（name/description/version/complexity/compatibility）
- [ ] description 含触发词 + when-not-to-use + 相邻 skill 分工
- [ ] 正文 imperative voice、无第二人称、无 XML 标签
- [ ] 按 §3.2 类型放入对应骨架或说明偏离理由
- [ ] ≥1 个真实任务验证记录（L2）或 eval prompts（L1）或人工验收记录（L3）
- [ ] references/ 加载指引明确（complex 级必须有）
- [ ] 与相邻 skill 无职责重叠（查 §0 分工表）
- [ ] README.md 齐备（来源、参数、晋升/退役条件）

## 7. 案例索引

| 案例 | 类型 | 评估级 | 状态 | 说明 |
|---|---|---|---|---|
| `xpert-wave-runner` | 流水线型（项目级） | L2 | under_review 孵化中 | xpert 42 波生产蒸馏；坑位源 `/Users/pray/project/xpert/docs/retro/2026-12-04-wave-runner-retro.md` |
| `skill-forge` | 工具型（流程守门） | L2 | under_review 孵化中 | 本工作流的可执行载体；首次真实使用后评估晋升 |
| `lute-skills-creator` | 工具型 | L1 | skills/ 正式 | 本仓执行器，Iron Law + CSO |
| `lute-skills-eval` | 工具型 | L1 | skills/ 正式 | 六维评估，score≥85 门禁 |

## 8. 维护

- 本文档是规范层：修改需同步检查 §0 分工表与下游引用（skill-forge、各 SKILL.md）。
- `docs/universal-skill-schema.md` 变更时，本文件 §3.1 只引用不复制，无需同步正文。
- 季度盘点（见 `docs/reviews/skill-inventory-*.md`）若发现规范与实践漂移，以盘点报告为输入修订本文档。
