---
name: xpert-7709037528410853156
description: "需求预测工作流是“需求计划与预测”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“模型基准预测形成且运营侧提交调整申请”启动，编排原子Skill并交付“经规则判定与审批的调整后需求预测及调整依据记录”。 触发：记录需求调整依据、需求预测工作流、需求计划专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037528410853156"
  s2: "需求预测工作流"
  s3: "记录需求调整依据"
  experts: ["AGT-016"]
  source: xpert-answer-pack
---
# 记录需求调整依据

> 二级工作流「需求预测工作流」· 三级任务「记录需求调整依据」· tid `7709037528410853156` · 隶属专家 AGT-016 · 状态 ready

## 技能说明

需求预测工作流是“需求计划与预测”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“模型基准预测形成且运营侧提交调整申请”启动，编排原子Skill并交付“经规则判定与审批的调整后需求预测及调整依据记录”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **受理判定四要件完整且口径正确** — 30条申请均须完成受理判定：字段完整+SKU在基线台账+目标月份在2027-04至2027-09窗口+同SKU同月无重复；通过27条、退回补正3条，不得漏判或错分
2. **K1~K4合规核验完整且要件口径正确** — 30条×4要件=120项判定，K1类型通过29、K2幅度通过28、K3依据通过28、K4趋势通过28，合计通过113、未通过7
3. **结果分类优先级与互斥正确** — 判定优先级为受理判定→幅度边界→K1~K4合规；合规受理20、不合规驳回5、超幅度转专项2、退回补正3，四类互斥合计30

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

- 本地安装：`cp -r xpert-skills/7709037528410853156 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037528410853156/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
