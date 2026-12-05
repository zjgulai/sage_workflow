---
name: xpert-7709037442858929983
description: "设施与作业安全治理工作流是「运营与设施管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖设施安全检查、缺陷登记、风险识别、整改计划与进度跟踪的全链路质量门禁。 触发：制定安全整改计划、设施与作业安全治理工作流、安全管理专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037442858929983"
  s2: "设施与作业安全治理工作流"
  s3: "制定安全整改计划"
  experts: ["AGT-050", "AGT-018"]
  source: xpert-answer-pack
---
# 制定安全整改计划

> 二级工作流「设施与作业安全治理工作流」· 三级任务「制定安全整改计划」· tid `7709037442858929983` · 隶属专家 AGT-050, AGT-018 · 状态 ready

## 技能说明

设施与作业安全治理工作流是「运营与设施管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖设施安全检查、缺陷登记、风险识别、整改计划与进度跟踪的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **整改范围圈定正确** — 24项缺陷整改项全部纳入计划，无豁免；正确区分重大隐患9项/较大隐患10项/一般隐患5项；敏感占用15项与非敏感9项判定正确
2. **分批装批规则正确** — 同场所按敏感性分两条流装批，期限升序贪心，每批≤5项且人力峰值≤产能上限（HD16/HN12/HB12人），批次工期=成员最长工期
3. **倒排里程碑计算正确** — M4=批次内最早法规要求完成日；M3=M4-2工作日；M2=M4-5工作日；M1=施工开始日-1工作日；采购下单=施工开始日-最长物料周期；M0=下单日-5工作日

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

- 本地安装：`cp -r xpert-skills/7709037442858929983 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037442858929983/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
