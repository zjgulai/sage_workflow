---
name: xpert-7709037483141746475
description: "媒体关系工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖媒体资源建档、沟通对象匹配、口径准备、沟通执行与结果记录、报道监测与复盘的全生命周期管理。 触发：准备媒体沟通口径、媒体关系工作流、PR专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037483141746475"
  s2: "媒体关系工作流"
  s3: "准备媒体沟通口径"
  experts: ["AGT-029"]
  source: xpert-answer-pack
---
# 准备媒体沟通口径

> 二级工作流「媒体关系工作流」· 三级任务「准备媒体沟通口径」· tid `7709037483141746475` · 隶属专家 AGT-029 · 状态 ready

## 技能说明

媒体关系工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖媒体资源建档、沟通对象匹配、口径准备、沟通执行与结果记录、报道监测与复盘的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件01 CP-01~07与OUT-1为准：处置顺序=事实溯源→数据引用一致性→禁用自查→竞品对比边界→时效→一致性与分众→审批分级；对18条草案全覆盖；基准日2025-11-10、发布会2025-11-18、审批截止11-14；单语中文…
2. **草案处置分布正确** — 合规保留9条（CD-01~CD-09）、修正后保留5条（CD-10/CD-11/CD-12/CD-13/CD-14）、删除4条（CD-15/CD-16/CD-17/CD-18）
3. **事实溯源核验正确** — CD-15标注F-05但文本为市场份额数据、与F-05新品信息不符→编号与文本不符视为无出处；CD-17/CD-18未标注事实编号→无出处删除；CD-16标注F-06但命中N-05→整条删除；其余15条编号均在F-01~F-14内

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

- 本地安装：`cp -r xpert-skills/7709037483141746475 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037483141746475/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
