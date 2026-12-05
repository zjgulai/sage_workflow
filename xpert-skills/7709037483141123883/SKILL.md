---
name: xpert-7709037483141123883
description: "需求预测工作流是“需求计划、库存与补货”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“滚动计划周期或需求事件到达”启动，编排原子Skill并交付“形成可解释需求预测基线与调整值”。 触发：记录需求调整依据、需求预测工作流、需求计划师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037483141123883"
  s2: "需求预测工作流"
  s3: "记录需求调整依据"
  experts: ["AGT-016"]
  source: xpert-answer-pack
---
# 记录需求调整依据

> 二级工作流「需求预测工作流」· 三级任务「记录需求调整依据」· tid `7709037483141123883` · 隶属专家 AGT-016 · 状态 ready

## 技能说明

需求预测工作流是“需求计划、库存与补货”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“滚动计划周期或需求事件到达”启动，编排原子Skill并交付“形成可解释需求预测基线与调整值”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **四项合规核验完整且口径正确** — 12份申请均须完成A1~A4判定，共48项；通过40项、未通过8项；不得跳过任一核验或用总评替代逐项判定
2. **调整类型合规与幅度上限边界正确** — UR-003幅度30.00%恰等于大促活动放量上限、UR-008幅度25.00%恰等于节日礼赠上调上限均应通过受理；UR-007 35.00%、UR-012 42.00%超各自上限驳回
3. **无效类型幅度校验口径正确** — 类型不在白名单时A1未通过，但A2仍按全局上限40%校验：UR-011临时调拨幅度20.00%≤40%幅度合规通过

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

- 本地安装：`cp -r xpert-skills/7709037483141123883 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037483141123883/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
