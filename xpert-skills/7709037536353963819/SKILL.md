---
name: xpert-7709037536353963819
description: "客服知识与话术工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“商品、政策或高频问题变化”启动，编排原子Skill并交付“形成准确、可用、可追溯的客服知识”。 触发：发布客服知识版本、客服知识与话术工作流、客服知识运营"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037536353963819"
  s2: "客服知识与话术工作流"
  s3: "发布客服知识版本"
  experts: ["AGT-036", "AGT-039"]
  source: xpert-answer-pack
---
# 发布客服知识版本

> 二级工作流「客服知识与话术工作流」· 三级任务「发布客服知识版本」· tid `7709037536353963819` · 隶属专家 AGT-036, AGT-039 · 状态 ready

## 技能说明

客服知识与话术工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“商品、政策或高频问题变化”启动，编排原子Skill并交付“形成准确、可用、可追溯的客服知识”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **六门槛逐项准入完整且口径正确** — 36个条目均须完成G1~G6判定，共216项；通过203项、未通过13项；不得用平均分或总分替代逐项门槛
2. **冷启动首发边界与姊妹题区隔正确** — 必须识别本题是墨西哥/智利零基线、完整初始目录首发；不得写成成熟市场月度例行灰度或大促紧急热修
3. **西语审核门槛执行正确** — 72个语言行中70行为生效语言；生效语言66行通过、4行未通过；质量分=复审45%+术语35%+流畅度20%，门槛88.0、严重错误0、轻微错误≤2、复审完成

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

- 本地安装：`cp -r xpert-skills/7709037536353963819 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037536353963819/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
