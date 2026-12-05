---
name: xpert-7709037461355630377
description: " 触发：制定广告预算方案、效果广告投放工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037461355630377"
  s2: "效果广告投放工作流"
  s3: "制定广告预算方案"
  experts: ["AGT-032"]
  source: xpert-answer-pack
---
# 制定广告预算方案

> 二级工作流「效果广告投放工作流」· 三级任务「制定广告预算方案」· tid `7709037461355630377` · 隶属专家 AGT-032 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **预算总盘约束计算正确** — 按BA-01同时计算现金预算上限1,900,000、环比增长上限1,380,000×1.35=1,863,000、ROI隐含上限9,450,000/5.25=1,800,000，并取最小值得月度广告预算总盘1,800,000；明确指出bin…
2. **常规盘与机动金结构正确** — 机动金=预算总盘×12%=216,000；常规投放盘=1,800,000-216,000=1,584,000；机动金不进入平台×目标初始分配矩阵
3. **目标需求权重与目标分配正确** — 需求金额=目标成果量×最高可承受CPA×战略系数：拉新10,500×90×1.10=1,039,500、复购12,600×31×1.00=390,600、清库存18,000×17×1.05=321,300；权重59.3525%/22.302…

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

- 本地安装：`cp -r xpert-skills/7709037461355630377 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037461355630377/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
