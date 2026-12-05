---
name: xpert-7709037528409476900
description: "内容选题与排期工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖内容选题收集、方向筛选、趋势识别、排期制定与发布执行的全链路质量门禁。 触发：识别内容趋势话题、内容选题与排期工作流、内容运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037528409476900"
  s2: "内容选题与排期工作流"
  s3: "识别内容趋势话题"
  experts: ["AGT-030"]
  source: xpert-answer-pack
---
# 识别内容趋势话题

> 二级工作流「内容选题与排期工作流」· 三级任务「识别内容趋势话题」· tid `7709037528409476900` · 隶属专家 AGT-030 · 状态 ready

## 技能说明

内容选题与排期工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖内容选题收集、方向筛选、趋势识别、排期制定与发布执行的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **完整执行RT-001~010判定规则** — 对附件01全部48条信号按判定顺序逐条分类，输出主推/借势/观察/不采用四档，分类计数=主推7/借势16/观察13/不采用12
2. **主推话题识别准确** — 7条主推（S-01/S-02/S-14/S-15/S-16/S-17/S-42）全部满足RT-003全部条件：量≥20000+增长≥50%+峰值在适用窗口+适配高+负面≤10%+非一次性+风险等级低
3. **有效性门槛与例外通道判定** — 5条信号不足不采用全部正确：S-11（量3200）、S-13（量4100增11%）、S-28（量3900增14%）、S-37（量3500增9%）、S-47（量2800增12%）；S-10与S-21经例外通道（量≥附件05同类型基准中位数×1…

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

- 本地安装：`cp -r xpert-skills/7709037528409476900 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037528409476900/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
