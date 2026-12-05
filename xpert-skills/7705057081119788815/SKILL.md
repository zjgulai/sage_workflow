---
name: xpert-7705057081119788815
description: "达人筛选与合作工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖达人建库、筛选评估、内容风险核查、合作谈判、回报测算、履约管理与效果复盘的全生命周期管理。 触发：提交达人合作审批、达人筛选与合作工作流、达人运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7705057081119788815"
  s2: "达人筛选与合作工作流"
  s3: "提交达人合作审批"
  experts: ["AGT-033"]
  source: xpert-answer-pack
---
# 提交达人合作审批

> 二级工作流「达人筛选与合作工作流」· 三级任务「提交达人合作审批」· tid `7705057081119788815` · 隶属专家 AGT-033 · 状态 ready

## 技能说明

达人筛选与合作工作流是「品牌营销」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖达人建库、筛选评估、内容风险核查、合作谈判、回报测算、履约管理与效果复盘的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **风险准入判定正确** — 12人全部判定；驳回2人（KR-05严重违规+4次+高风险、KR-09违规恰3次含本数+高风险）、条件通过4人、通过6人
2. **合同要件核对正确** — 4项要件（主体/排他/授权/付款节点）齐全10人、缺项2人（KR-03付款节点2<3、KR-06主体非白名单）；KR-11授权恰3月、KR-01等付款恰3节点均含本数通过
3. **会签判定与流转映射正确** — 会签齐全5人、含条件3人、缺项2人、驳回2人；流转可流转2人、有条件流转3人、会签待补1人、不予流转1人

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

- 本地安装：`cp -r xpert-skills/7705057081119788815 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7705057081119788815/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
