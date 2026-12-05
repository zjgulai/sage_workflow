---
name: xpert-7709037477776461604
description: "媒体关系工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖媒体资源建档、沟通对象匹配、口径准备、沟通执行与结果记录、报道监测与复盘的全生命周期管理。 触发：匹配媒体沟通对象、媒体关系工作流、PR专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037477776461604"
  s2: "媒体关系工作流"
  s3: "匹配媒体沟通对象"
  experts: ["AGT-029"]
  source: xpert-answer-pack
---
# 匹配媒体沟通对象

> 二级工作流「媒体关系工作流」· 三级任务「匹配媒体沟通对象」· tid `7709037477776461604` · 隶属专家 AGT-029 · 状态 ready

## 技能说明

媒体关系工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖媒体资源建档、沟通对象匹配、口径准备、沟通执行与结果记录、报道监测与复盘的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件05 SEL-01~08为准：处理顺序=候选准入（类型+口径权限）→状态排除→评分→排序→预算贪心→联系人推荐；基准日2025-11-20；3个波次全覆盖；受控词表精确匹配；口径权限∈任务允许集合才入候选
2. **候选准入与排除判定正确** — 类型候选：W1=19/W2=16/W3=20；口径权限剔除：W1=5(M03/M12/M22/M23/M30受限)、W2=4(M02/M06常规+M03受限+M07常规)、W3=1(M03)；状态排除：W1=5/W2=6/W3=8；排除窗口…
3. **匹配评分计算正确** — 匹配分=主题分+产品线分+受众分+层级分+合作分+等级分+状态修正；例：W3 M24=20+15+20+20+20+15+5=115、W1 M07=10+30+20+20+10+10+5=105；产品线分主推30/关联15/无0；受众分MI…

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

- 本地安装：`cp -r xpert-skills/7709037477776461604 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037477776461604/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
