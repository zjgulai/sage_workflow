---
name: xpert-7709037528409853732
description: "整合营销传播工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「传播策略与内容就绪」启动，编排跨渠道内容核验、口径统一、合规审查与投放复盘的原子Skill，交付可量化、可验证的整合传播结论。 触发：核验传播内容一致性、整合营销传播工作流、品牌传播专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037528409853732"
  s2: "整合营销传播工作流"
  s3: "核验传播内容一致性"
  experts: ["AGT-029", "AGT-030"]
  source: xpert-answer-pack
---
# 核验传播内容一致性

> 二级工作流「整合营销传播工作流」· 三级任务「核验传播内容一致性」· tid `7709037528409853732` · 隶属专家 AGT-029, AGT-030 · 状态 ready

## 技能说明

整合营销传播工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「传播策略与内容就绪」启动，编排跨渠道内容核验、口径统一、合规审查与投放复盘的原子Skill，交付可量化、可验证的整合传播结论。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **跨渠道采集完整性** — 24条素材须覆盖达人合作内容8条、私域朋友圈素材6条、线下母婴店物料5条、电商详情嵌套素材5条，且发布日期均落在2026Q3采集窗口
2. **品牌事实锚定正确** — 3个产品×6个维度共18条标准表述必须作为唯一比对锚；不得用语义相近、历史海报或个人经验替代
3. **多维一致性核验准确** — 24×6=144项核验中通过121项、偏差23项；D1~D6偏差数为3/6/3/3/5/3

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

- 本地安装：`cp -r xpert-skills/7709037528409853732 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037528409853732/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
