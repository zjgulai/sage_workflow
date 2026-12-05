---
name: xpert-7709037488170700580
description: "媒体关系工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖媒体资源建档、沟通对象匹配、口径准备、沟通执行与结果记录、报道监测与复盘的全生命周期管理。 触发：准备媒体沟通口径、媒体关系工作流、PR专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488170700580"
  s2: "媒体关系工作流"
  s3: "准备媒体沟通口径"
  experts: ["AGT-029"]
  source: xpert-answer-pack
---
# 准备媒体沟通口径

> 二级工作流「媒体关系工作流」· 三级任务「准备媒体沟通口径」· tid `7709037488170700580` · 隶属专家 AGT-029 · 状态 ready

## 技能说明

媒体关系工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖媒体资源建档、沟通对象匹配、口径准备、沟通执行与结果记录、报道监测与复盘的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件01 M-01~M-08与OUT-1为准：处置顺序=要素齐备性→事实溯源→缺陷与定性口径→数字与时效→禁用自查→批次边界→分层版本→审批分级；对16条草案全覆盖；基准日2025-11-21、公告日2025-11-24、口径审批截止11…
2. **要素齐备性自查正确** — 按RE-01~RE-12逐要素核对V1~V4覆盖：12项要素全部齐备；V1覆盖全部要素、V2覆盖7项、V3覆盖4项、V4覆盖6项、RE-12全版本标注
3. **草案处置分布正确** — 合规保留6条（CD-01/CD-03/CD-04/CD-06/CD-08/CD-15）、修正后保留5条（CD-02/CD-05/CD-07/CD-09/CD-16）、删除5条（CD-10/CD-11/CD-12/CD-13/CD-14）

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

- 本地安装：`cp -r xpert-skills/7709037488170700580 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488170700580/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
