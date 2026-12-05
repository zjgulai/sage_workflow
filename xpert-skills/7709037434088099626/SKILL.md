---
name: xpert-7709037434088099626
description: "设施与作业安全治理工作流是「运营与设施管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖设施安全检查、缺陷登记、风险识别、整改计划与进度跟踪的全链路质量门禁。 触发：记录安全检查缺陷、设施与作业安全治理工作流、安全管理专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037434088099626"
  s2: "设施与作业安全治理工作流"
  s3: "记录安全检查缺陷"
  experts: ["AGT-050", "AGT-018"]
  source: xpert-answer-pack
---
# 记录安全检查缺陷

> 二级工作流「设施与作业安全治理工作流」· 三级任务「记录安全检查缺陷」· tid `7709037434088099626` · 隶属专家 AGT-050, AGT-018 · 状态 ready

## 技能说明

设施与作业安全治理工作流是「运营与设施管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖设施安全检查、缺陷登记、风险识别、整改计划与进度跟踪的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **缺陷总数与设施分布正确** — 判定=不符合行生成缺陷：总数74条；按设施HD=16/HN=11/HB=11/DC=10/CW=10/SH=6/CD=6/SZ=4；判定=符合132行、不适用4行不生成
2. **缺陷级别按矩阵判定而非检查员建议（DL-02）** — 74条缺陷级别=矩阵判定：重大6/较大38/一般30；10条检查员建议级别不一致被纠正（9条低估+1条高估SAF-027）
3. **缺陷编号规则正确（DL-05）** — 缺陷编号SAF-001~SAF-074连续无缺号，按附件02→03顺序+文件内行序；HD=001~016、HN=017~027、HB=028~038、DC=039~048、CW=049~058、SH=059~064、CD=065~070、S…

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

- 本地安装：`cp -r xpert-skills/7709037434088099626 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037434088099626/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
