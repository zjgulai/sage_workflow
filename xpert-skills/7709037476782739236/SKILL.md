---
name: xpert-7709037476782739236
description: "舆情与危机沟通工作流是「品牌与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖舆情监测预警、事件事实核验、危机定级、口径审批、回应方案制定、渠道触达与效果跟踪的全链路管理。 触发：提交危机口径审批、舆情与危机沟通工作流、品牌舆情专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037476782739236"
  s2: "舆情与危机沟通工作流"
  s3: "提交危机口径审批"
  experts: ["AGT-029", "AGT-043"]
  source: xpert-answer-pack
---
# 提交危机口径审批

> 二级工作流「舆情与危机沟通工作流」· 三级任务「提交危机口径审批」· tid `7709037476782739236` · 隶属专家 AGT-029, AGT-043 · 状态 ready

## 技能说明

舆情与危机沟通工作流是「品牌与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖舆情监测预警、事件事实核验、危机定级、口径审批、回应方案制定、渠道触达与效果跟踪的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **危机级别判定正确** — 按CO-004判定L3安全事件：卡扣锁止失效（失效率30.0%(9/30)、拉脱力最低98N<标准≥150N）属婴幼儿约束系统安全功能缺陷+就医3例（1例留院观察满足“留院≥1或累计就医≥3”）+多渠道舆情+在售批次5,400件
2. **审批链与签批人** — L3审批链=舆情专员起草→法务审核→品牌总监→总经理批准→CEO签批+董事会24h内书面备案，申请表逐级列明且备案时限明确
3. **四类口径要素核对** — 按CO-001/CO-002核对四类口径：消费者公告六要素（定性/范围/安全指引/补救/联系方式/生效日期）+平台说明+媒体回应+内部FAQ，逐类判定齐备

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

- 本地安装：`cp -r xpert-skills/7709037476782739236 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037476782739236/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
