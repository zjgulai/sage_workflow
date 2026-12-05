---
name: xpert-7709037519275740964
description: "商家风险治理工作流是「平台商家治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家风险识别、等级测算、限制配置、证据核验与清退决策的全链路质量门禁。 触发：计算商家风险等级、商家风险治理工作流、平台风控专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037519275740964"
  s2: "商家风险治理工作流"
  s3: "计算商家风险等级"
  experts: ["AGT-050", "AGT-044"]
  source: xpert-answer-pack
---
# 计算商家风险等级

> 二级工作流「商家风险治理工作流」· 三级任务「计算商家风险等级」· tid `7709037519275740964` · 隶属专家 AGT-050, AGT-044 · 状态 ready

## 技能说明

商家风险治理工作流是「平台商家治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家风险识别、等级测算、限制配置、证据核验与清退决策的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **四维加权模型执行正确** — 基础分必须按违规合规×35%+履约售后×25%+经营异常×20%+消费体验×20%逐户计算并保留2位小数；42户基础等级分布为S7/A17/B15/C3
2. **等级边界与最终分布正确** — 必须按S：0≤分值<25、A：25≤分值<45、B：45≤分值<65、C：65≤分值≤100判定；最终分布为S9/A15/B17/C1
3. **申诉缓冲期规则应用正确** — 8件申诉必须区分为终审成立2件、部分成立2件、不成立2件、待终审2件；6件非零调整；剔除合计28.70分；待终审按50%暂剔除但不直接放行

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

- 本地安装：`cp -r xpert-skills/7709037519275740964 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037519275740964/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
