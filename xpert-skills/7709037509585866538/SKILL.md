---
name: xpert-7709037509585866538
description: "整合营销传播工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖营销传播目标设定、渠道策略制定、预算分配与约束校验、传播内容一致性核验与效果复盘的全链路管理。 触发：分配传播渠道预算、整合营销传播工作流、品牌营销经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509585866538"
  s2: "整合营销传播工作流"
  s3: "分配传播渠道预算"
  experts: ["AGT-029", "AGT-030"]
  source: xpert-answer-pack
---
# 分配传播渠道预算

> 二级工作流「整合营销传播工作流」· 三级任务「分配传播渠道预算」· tid `7709037509585866538` · 隶属专家 AGT-029, AGT-030 · 状态 ready

## 技能说明

整合营销传播工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖营销传播目标设定、渠道策略制定、预算分配与约束校验、传播内容一致性核验与效果复盘的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **增量预算边界与短周期冲刺场景识别正确** — 明确3,600,000.00元是618大促增量追加盘，窗口2027-05-08至2027-06-18共42天；不得按年度常规预算全年节奏处理
2. **保底/上限与ROAS门槛上浮校验正确** — 逐渠道计算大促ROAS门槛=基础门槛+上浮值；天猫/抖音/微信/达人通过，小红书未通过并冻结至保底320,000.00元
3. **超限释放和再分配算法正确** — 微信释放60,000.00元、达人释放100,000.00元、小红书冻结释放200,000.00元；释放池360,000.00元全部承接，天猫350,000.00元、抖音10,000.00元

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

- 本地安装：`cp -r xpert-skills/7709037509585866538 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509585866538/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
