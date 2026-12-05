---
name: xpert-7709037435623608100
description: "内容选题与排期工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖内容选题收集、方向筛选、趋势识别、排期制定与发布执行的全链路质量门禁。 触发：筛选内容选题方向、内容选题与排期工作流、内容运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037435623608100"
  s2: "内容选题与排期工作流"
  s3: "筛选内容选题方向"
  experts: ["AGT-030"]
  source: xpert-answer-pack
---
# 筛选内容选题方向

> 二级工作流「内容选题与排期工作流」· 三级任务「筛选内容选题方向」· tid `7709037435623608100` · 隶属专家 AGT-030 · 状态 ready

## 技能说明

内容选题与排期工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖内容选题收集、方向筛选、趋势识别、排期制定与发布执行的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **完整执行SC-001~005门禁规则** — 对附件01全部60条选题逐条执行五道门禁检查，否决21条，命中规则编号齐全
2. **否决选题识别准确** — 正确识别全部21条否决选题及各自命中规则：T-18/T-27/T-29/T-45/T-54/T-59合规红线、T-17/T-30/T-33/T-38/T-48/T-57渠道适配、T-13/T-36/T-40人群适配、T-14/T-35/T-…
3. **合规红线识别** — 6条含医疗宣称/绝对化/诊断暗示/竞品贬低的选题（T-18安胎助眠、T-27治疗孕吐、T-29安胎茶缓解孕吐、T-45安胎护胎预防早产、T-54医疗级滋补品、T-59诊断抑郁自测）全部命中GT-01否决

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

- 本地安装：`cp -r xpert-skills/7709037435623608100 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037435623608100/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
