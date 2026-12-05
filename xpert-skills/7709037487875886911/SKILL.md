---
name: xpert-7709037487875886911
description: "整合营销传播工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖营销传播目标设定、渠道策略制定、预算分配与约束校验、传播内容一致性核验与效果复盘的全链路管理。 触发：分配传播渠道预算、整合营销传播工作流、品牌营销经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037487875886911"
  s2: "整合营销传播工作流"
  s3: "分配传播渠道预算"
  experts: ["AGT-029", "AGT-030"]
  source: xpert-answer-pack
---
# 分配传播渠道预算

> 二级工作流「整合营销传播工作流」· 三级任务「分配传播渠道预算」· tid `7709037487875886911` · 隶属专家 AGT-029, AGT-030 · 状态 ready

## 技能说明

整合营销传播工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖营销传播目标设定、渠道策略制定、预算分配与约束校验、传播内容一致性核验与效果复盘的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **年度预算分配完整且守恒** — 8个渠道均须有最终年度预算，最终合计等于年度总预算；任一渠道缺失、重复或合计不等均不得分
2. **保底、上限与ROAS门槛校验正确** — 必须逐渠道执行保底抬升、上限截断和ROAS门槛；预测ROAS等于门槛按达标处理，低于门槛压至保底
3. **约束桥接与基础分配复算正确** — 初始合计、保底抬升、ROAS释放、达人释放、上限释放和基础分配之间必须形成闭合桥接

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

- 本地安装：`cp -r xpert-skills/7709037487875886911 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037487875886911/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
