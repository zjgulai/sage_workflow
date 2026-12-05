---
name: xpert-7709037390917504804
description: "零售税务管理工作流是「财务法务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「税制规则收集与市场销售证据汇总」启动，编排税务义务识别、跨区域税差核对、风险事项跟踪与申报合规管理等原子Skill，交付「可审计的税务义务清单、税差核对结论与风险跟踪报告」。 触发：跟踪税务风险事项、零售税务管理工作流、税务专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037390917504804"
  s2: "零售税务管理工作流"
  s3: "跟踪税务风险事项"
  experts: ["AGT-042"]
  source: xpert-answer-pack
---
# 跟踪税务风险事项

> 二级工作流「零售税务管理工作流」· 三级任务「跟踪税务风险事项」· tid `7709037390917504804` · 隶属专家 AGT-042 · 状态 ready

## 技能说明

零售税务管理工作流是「财务法务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「税制规则收集与市场销售证据汇总」启动，编排税务义务识别、跨区域税差核对、风险事项跟踪与申报合规管理等原子Skill，交付「可审计的税务义务清单、税差核对结论与风险跟踪报告」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **输入完整性与场景区隔** — 完整使用5份附件；30笔事项不增不减；覆盖6区域、4渠道、8类风险；明确本题为2026-10常规月度跟踪，非大促清零专项。
2. **逾期天数与状态机判定** — 以2026-10-31减去截止日逐笔计算逾期天数；开放事项按0/7/14/30天界值迁移；已关闭事项独立归档。
3. **税额敞口量化** — 本金敞口直接取台账金额；滞纳敞口=本金×区域日滞纳率×MAX(逾期天数,0)；总敞口=本金+滞纳；金额保留2位。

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

- 本地安装：`cp -r xpert-skills/7709037390917504804 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037390917504804/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
