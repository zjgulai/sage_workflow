---
name: xpert-7709037500567965483
description: "渠道战略与拓展工作流是「渠道与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖渠道合作条件评估、进入方案制定、盈利模型测算与合作审批的全周期渠道决策管理。 触发：制定渠道进入方案、渠道战略与拓展工作流、渠道拓展经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037500567965483"
  s2: "渠道战略与拓展工作流"
  s3: "制定渠道进入方案"
  experts: ["AGT-024", "AGT-025"]
  source: xpert-answer-pack
---
# 制定渠道进入方案

> 二级工作流「渠道战略与拓展工作流」· 三级任务「制定渠道进入方案」· tid `7709037500567965483` · 隶属专家 AGT-024, AGT-025 · 状态 ready

## 技能说明

渠道战略与拓展工作流是「渠道与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖渠道合作条件评估、进入方案制定、盈利模型测算与合作审批的全周期渠道决策管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **SKU三阶段筛选完整且漏斗闭合** — 24个候选SKU必须逐项经历阶段一合规、阶段二物流、阶段三商业判定；通过数为19/15/12；剔除数为5/4/3；最终入选12个且漏斗闭合差为0
2. **阶段一合规证据判定正确** — 阶段一剔除SKU13/SKU14/SKU15/SKU16/SKU17，原因分别落在认证未就绪、成分受限或带电/电器首批禁入；不得把合规剔除误判为物流或商业失败
3. **阶段二跨境物流约束判定正确** — 阶段二剔除SKU18/SKU19/SKU20/SKU21；重量≤2.5kg、最长边≤60cm、运费/售价≤30%、无冷链必须同时成立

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

- 本地安装：`cp -r xpert-skills/7709037500567965483 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037500567965483/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
