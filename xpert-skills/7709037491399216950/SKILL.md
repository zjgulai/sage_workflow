---
name: xpert-7709037491399216950
description: "设施与作业安全治理工作流是「运营与设施管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖设施安全检查、缺陷登记、风险识别、整改计划与进度跟踪的全链路质量门禁。 触发：记录安全检查缺陷、设施与作业安全治理工作流、安全管理专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037491399216950"
  s2: "设施与作业安全治理工作流"
  s3: "记录安全检查缺陷"
  experts: ["AGT-050", "AGT-018"]
  source: xpert-answer-pack
---
# 记录安全检查缺陷

> 二级工作流「设施与作业安全治理工作流」· 三级任务「记录安全检查缺陷」· tid `7709037491399216950` · 隶属专家 AGT-050, AGT-018 · 状态 ready

## 技能说明

设施与作业安全治理工作流是「运营与设施管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖设施安全检查、缺陷登记、风险识别、整改计划与进度跟踪的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **缺陷总数与归集口径正确** — 两组检查记录共212行（A组106/B组106），判定=不符合83行（A42/B41）→归集缺陷52条；判定=符合121行、不适用8行不生成缺陷
2. **严重度按矩阵判定而非检查员建议（RI-02/RI-06）** — 52条缺陷级别=情形码矩阵基准级：重大15/较大27/一般10；检查员建议级别与矩阵不一致的19条已纠正/仲裁
3. **双记归并与单记标注正确（RI-03/ARB-01）** — 双记31条按同设施+同检查项+同情形码归并为一条缺陷；单记21条标注单方发现（仅A组11条、仅B组10条）并列复查安排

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

- 本地安装：`cp -r xpert-skills/7709037491399216950 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037491399216950/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
