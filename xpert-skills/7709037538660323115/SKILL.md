---
name: xpert-7709037538660323115
description: "设施与作业安全治理工作流是「运营与设施管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖设施安全检查、缺陷登记、风险识别、整改计划与进度跟踪的全链路质量门禁。 触发：制定安全整改计划、设施与作业安全治理工作流、安全管理专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037538660323115"
  s2: "设施与作业安全治理工作流"
  s3: "制定安全整改计划"
  experts: ["AGT-050", "AGT-018"]
  source: xpert-answer-pack
---
# 制定安全整改计划

> 二级工作流「设施与作业安全治理工作流」· 三级任务「制定安全整改计划」· tid `7709037538660323115` · 隶属专家 AGT-050, AGT-018 · 状态 ready

## 技能说明

设施与作业安全治理工作流是「运营与设施管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖设施安全检查、缺陷登记、风险识别、整改计划与进度跟踪的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **整改范围与缺陷覆盖正确** — 26项措施=四专业（温控WD7/消防XF7/货架JG6/用电YD6），附件01共36条缺陷（重大9/较大16/一般11）全部被措施覆盖无遗漏；缺陷严重度正确传导为措施调度优先级依据
2. **依赖网络与倒排期限正确（R-01~04/R-06）** — 26项措施FS依赖正确（用电先行：冷库电气隔离YD-03完成后温控停机施工WD-01/02/03、消防XF-03、WD-04方可开工；温控链WD-01/02/03→WD-05→WD-06→WD-07；JG-03依赖WD-01/02/03）；…
3. **并行合并排期可行（R-05/R-07）** — 按并行SGS在2026-03-09~05-08共41个工作日内排入全部26项；每时点按「倒排LF升序→关联缺陷最高严重度降序→工期降序→编号升序」排序落位；区域在制上限（冷库1/常温暂存2/分拣2/办公3）、班组编制（WD8/XF6/JG1…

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

- 本地安装：`cp -r xpert-skills/7709037538660323115 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037538660323115/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
