---
name: xpert-7709037404363755283
description: "内容选题与排期工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖内容选题收集、方向筛选、趋势识别、排期制定与发布执行的全链路质量门禁。 触发：识别内容趋势话题、内容选题与排期工作流、内容运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037404363755283"
  s2: "内容选题与排期工作流"
  s3: "识别内容趋势话题"
  experts: ["AGT-030"]
  source: xpert-answer-pack
---
# 识别内容趋势话题

> 二级工作流「内容选题与排期工作流」· 三级任务「识别内容趋势话题」· tid `7709037404363755283` · 隶属专家 AGT-030 · 状态 ready

## 技能说明

内容选题与排期工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖内容选题收集、方向筛选、趋势识别、排期制定与发布执行的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **完整执行TR-001~009判定规则** — 对附件01全部36条信号按判定顺序逐条分类，输出主推/借势/观察/不采用四档，分类计数=主推5/借势11/观察9/不采用11
2. **主推话题识别准确** — 5条主推（T-01/T-03/T-05/T-11/T-20）全部满足TR-005九项条件：有效量≥12000+增长≥35%+生命周期上升/高峰+峰值在2026-03-02~05-24+适配高+负面≤15%+风险标记无+覆盖≥2平台+非一次性…
3. **信号有效性核查正确** — TR-001判定3条不通过：T-33有效提及量2300<3000、T-34有效提及量2700<3000且刷量占比28.6%>25%（双因）、T-35有效提及量3300达标但营销号占比43.1%>35%（失真）；有效提及量=原始-疑似刷量-营…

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

- 本地安装：`cp -r xpert-skills/7709037404363755283 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037404363755283/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
