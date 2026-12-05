---
name: xpert-7709037470617128745
description: "公司战略与年度规划工作流是「公司战略」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖行业趋势研判、竞争位置评估、战略选项制定、方案价值测算、资源预算配置与战略审批提交的年度规划全链路决策门禁。 触发：制定公司战略选项、公司战略与年度规划工作流、战略规划专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037470617128745"
  s2: "公司战略与年度规划工作流"
  s3: "制定公司战略选项"
  experts: ["AGT-001", "AGT-003"]
  source: xpert-answer-pack
---
# 制定公司战略选项

> 二级工作流「公司战略与年度规划工作流」· 三级任务「制定公司战略选项」· tid `7709037470617128745` · 隶属专家 AGT-001, AGT-003 · 状态 ready

## 技能说明

公司战略与年度规划工作流是「公司战略」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖行业趋势研判、竞争位置评估、战略选项制定、方案价值测算、资源预算配置与战略审批提交的年度规划全链路决策门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **选项数量与增长路径覆盖** — 提交≥4个战略选项且覆盖品类纵深/渠道横向/海外出海三条增长路径，每个选项标注（增长路径×进入方式），选项间互斥或可组合并说明关系
2. **选项八要素完整性** — 每个选项完整包含战略意图/目标市场/核心路径/资源需求分年/关键里程碑/关键假设/主要风险/退出条件八要素，并标注（增长路径×进入方式）
3. **分年投入测算与预算约束** — 各选项分年投入合计与明细正确；每年≤4,500万元、三年≤13,500万元；单项>1,000万标注董事会审批；推荐组合逐年合计校验通过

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

- 本地安装：`cp -r xpert-skills/7709037470617128745 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037470617128745/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
