---
name: xpert-7709037467140427574
description: "设施与作业安全治理工作流是「运营与设施管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖设施安全检查、缺陷登记、风险识别、整改计划与进度跟踪的全链路质量门禁。 触发：跟踪安全整改进度、设施与作业安全治理工作流、安全管理专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467140427574"
  s2: "设施与作业安全治理工作流"
  s3: "跟踪安全整改进度"
  experts: ["AGT-050", "AGT-018"]
  source: xpert-answer-pack
---
# 跟踪安全整改进度

> 二级工作流「设施与作业安全治理工作流」· 三级任务「跟踪安全整改进度」· tid `7709037467140427574` · 隶属专家 AGT-050, AGT-018 · 状态 ready

## 技能说明

设施与作业安全治理工作流是「运营与设施管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖设施安全检查、缺陷登记、风险识别、整改计划与进度跟踪的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **状态判定优先级执行正确（TR-03）** — 60项任务按①已闭环②复查不合格-退回整改③待复查④逾期⑤未启动⑥滞后预警⑦正常整改中优先级判定：已闭环22/退回2/待复查5/逾期-问责7/逾期-督办8/逾期-提醒6/未启动3/滞后预警2/正常整改中5
2. **逾期判定与升级分级正确（TR-02/04）** — 逾期=计划完成日<2025-12-31且未闭环未报完成：21条（问责7/督办8/提醒6）；逾期天数=基准日-计划完成日自然日，≥15天问责、8~14天督办、1~7天提醒
3. **待复查队列与复查时限判定（TR-05）** — 待复查5条；报完成至基准日工作日数：华南仓喷淋16天/华北仓充电区13天/浦东报警联动12天/冷链制冷维保8天均>5→复查逾期4条；华东防汛物资3个工作日时限内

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

- 本地安装：`cp -r xpert-skills/7709037467140427574 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467140427574/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
