---
name: xpert-7709037531723976502
description: "整合营销传播工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「传播策略与内容就绪」启动，编排跨渠道内容核验、口径统一、合规审查与投放复盘的原子Skill，交付可量化、可验证的整合传播结论。 触发：制定整合传播方案、整合营销传播工作流、品牌传播策略经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037531723976502"
  s2: "整合营销传播工作流"
  s3: "制定整合传播方案"
  experts: ["AGT-029", "AGT-030"]
  source: xpert-answer-pack
---
# 制定整合传播方案

> 二级工作流「整合营销传播工作流」· 三级任务「制定整合传播方案」· tid `7709037531723976502` · 隶属专家 AGT-029, AGT-030 · 状态 ready

## 技能说明

整合营销传播工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「传播策略与内容就绪」启动，编排跨渠道内容核验、口径统一、合规审查与投放复盘的原子Skill，交付可量化、可验证的整合传播结论。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **传播目标分解完整且级联关系正确** — 必须建立唯一触达24000000人、归因GMV8800000.00元、新客订单15000单、有效互动800000次四项目标，并区分L0/L1层级
2. **初始KPI不闭合识别与返工逻辑正确** — 初始底部汇总须识别归因GMV短580612.06元、新客订单短428.51单、有效互动短44921.96次，共3项未闭合返工；唯一触达初始已达标
3. **受众分层与渠道组合准入正确** — 4层受众权重须为42/32/16/10且合计100；8个候选渠道中7个通过、C08因合规红线剔除

## 文件地图

| 路径 | 内容 |
|---|---|
| `examples/prompt.txt` | 提示词全文 + 附件清单 |
| `references/task.md` | 任务档案（场景摘要/关键数字） |
| `references/rubric.md` | 评分标准（判分点 × 7 维） |
| `references/golden.md` | 理想执行步骤 + 黄金回复 |
| `references/meta.json` | 结构化元数据 |
| `references/doubao.md` | 豆包实测评级与输出节选 |
| `assets/inputs/` | 输入附件原文件 |
| `assets/deliverables/` | 黄金交付物样例 |

## 安装与复用

本目录是标准 Agent Skill 包（SKILL.md + references/ + assets/）。

- 本地安装：`cp -r xpert-skills/7709037531723976502 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037531723976502/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
