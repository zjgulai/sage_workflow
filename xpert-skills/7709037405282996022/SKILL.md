---
name: xpert-7709037405282996022
description: "供应商准入工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「新供应商准入申请提交」启动，编排主数据建档、合规资质核验、准入结论判定与台账登记等原子Skill，交付「可审计的供应商主数据与准入结论」。 触发：记录供应商准入结论、供应商准入工作流、供应商开发专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037405282996022"
  s2: "供应商准入工作流"
  s3: "记录供应商准入结论"
  experts: ["AGT-014", "AGT-018"]
  source: xpert-answer-pack
---
# 记录供应商准入结论

> 二级工作流「供应商准入工作流」· 三级任务「记录供应商准入结论」· tid `7709037405282996022` · 隶属专家 AGT-014, AGT-018 · 状态 ready

## 技能说明

供应商准入工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「新供应商准入申请提交」启动，编排主数据建档、合规资质核验、准入结论判定与台账登记等原子Skill，交付「可审计的供应商主数据与准入结论」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **首次准入口径与结论规则适用正确** — 明确本题是新供应商首次准入，不是年度复评或退出程序；按RA-04先判一票否决，再按RA-03评分、RA-02/06票决推导结论；结论=条件通过而非无条件通过/不通过/暂缓
2. **一票否决项判定链完整且未触发判断正确** — 逐项输出V-01~05的证据、核验事实、判定和后续处理：五项均未触发；V-05因覆盖率106.0%≥100%最低线未触发，但低于120%目标线转入RC-05
3. **五维加权总分重算正确** — 资质合规88.25、质量体系81.00、技术样品86.30、交付产能76.65、商务财务81.10；总分=88.25×20%+81.00×25%+86.30×25%+76.65×15%+81.10×15%=83.14，落入75~89.99条…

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

- 本地安装：`cp -r xpert-skills/7709037405282996022 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037405282996022/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
