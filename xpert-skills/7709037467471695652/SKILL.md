---
name: xpert-7709037467471695652
description: "零售税务管理工作流是「财务法务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「税制规则收集与市场销售证据汇总」启动，编排税务义务识别、跨区域税差核对、风险事项跟踪与申报合规管理等原子Skill，交付「可审计的税务义务清单、税差核对结论与风险跟踪报告」。 触发：检查跨区域税务差异、零售税务管理工作流、税务专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467471695652"
  s2: "零售税务管理工作流"
  s3: "检查跨区域税务差异"
  experts: ["AGT-042"]
  source: xpert-answer-pack
---
# 检查跨区域税务差异

> 二级工作流「零售税务管理工作流」· 三级任务「检查跨区域税务差异」· tid `7709037467471695652` · 隶属专家 AGT-042 · 状态 ready

## 技能说明

零售税务管理工作流是「财务法务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「税制规则收集与市场销售证据汇总」启动，编排税务义务识别、跨区域税差核对、风险事项跟踪与申报合规管理等原子Skill，交付「可审计的税务义务清单、税差核对结论与风险跟踪报告」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **税后实收统一折算正确** — 72行模拟价盘均须完成本地税后实收与人民币折算；逐行加权合计3,805.11元必须等于36格区域组合合计3,805.11元，勾稽差0.00元
2. **含税税外口径区分正确** — 加拿大24行须按税外标价处理，新加坡和阿联酋48行须按含税标价处理；平台代收36行、商家申报36行；税额人民币922.75元=平台代收450.04元+商家申报472.71元
3. **税差偏离率判定正确** — 36格偏离率与四档计数必须正确：一致8格、轻度偏离18格、显著偏离8格、严重偏离2格；严重偏离为SKU-05|新加坡、SKU-12|新加坡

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

- 本地安装：`cp -r xpert-skills/7709037467471695652 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467471695652/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
