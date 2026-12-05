---
name: xpert-7709037529601265471
description: "公司战略与年度规划工作流是「公司战略与经营管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖公司级战略从环境扫描、竞争位置评估、方案测算、资源配置到审批提交的全链路决策门禁。 触发：评估公司竞争位置、公司战略与年度规划工作流、战略分析经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037529601265471"
  s2: "公司战略与年度规划工作流"
  s3: "评估公司竞争位置"
  experts: ["AGT-001", "AGT-003"]
  source: xpert-answer-pack
---
# 评估公司竞争位置

> 二级工作流「公司战略与年度规划工作流」· 三级任务「评估公司竞争位置」· tid `7709037529601265471` · 隶属专家 AGT-001, AGT-003 · 状态 ready

## 技能说明

公司战略与年度规划工作流是「公司战略与经营管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖公司级战略从环境扫描、竞争位置评估、方案测算、资源配置到审批提交的全链路决策门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **市场份额口径与双寡头格局判定正确** — 6个单元份额=单元GMV÷可及市场TAM×100%：DN1.3684%/DM1.7778%/DT0.8077%/NF1 1.3818%/NF2 1.9583%/NF3 1.2188%；CR2=42.0/42.0/37.0/44.0/42.5…
2. **维度A增长势能计算正确** — 增速差=我方同比−市场CAGR：DN+14.0/DM+5.4/DT−12.0/NF1−8.0/NF2+2.7/NF3+5.8pp；得分100/75/0/0/50/75
3. **维度B价格带适配计算正确** — 结构重合度=Σ_band min(我方带占比,市场带占比)：DN72/DM92/DT96/NF1 94/NF2 56/NF3 73；得分80/100/100/100/60/80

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

- 本地安装：`cp -r xpert-skills/7709037529601265471 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037529601265471/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
