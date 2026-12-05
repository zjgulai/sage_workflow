---
name: xpert-7709037519274430244
description: "供应商寻源工作流是“采购与供应链”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“品类开发或补货需求触发”启动，编排原子Skill并交付“形成可审计的候选供应商清单与推荐结论”。 触发：定义供应商寻源条件、供应商寻源工作流、采购专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037519274430244"
  s2: "供应商寻源工作流"
  s3: "定义供应商寻源条件"
  experts: ["AGT-014", "AGT-007"]
  source: xpert-answer-pack
---
# 定义供应商寻源条件

> 二级工作流「供应商寻源工作流」· 三级任务「定义供应商寻源条件」· tid `7709037519274430244` · 隶属专家 AGT-014, AGT-007 · 状态 ready

## 技能说明

供应商寻源工作流是“采购与供应链”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“品类开发或补货需求触发”启动，编排原子Skill并交付“形成可审计的候选供应商清单与推荐结论”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **年采购量推导正确** — 净用量=26,000,000×8.0g+11,000,000×12.0g+6,000,000×10.0g=400吨；年采购量=400×(1+2.0%损耗率)=408吨
2. **峰值月需求与产能门槛推导正确** — 月均=408÷12=34吨；峰值月=34×1.5=51吨；产能门槛=51×1.3=66.3吨/月（主供全量承接线），备供候选≥51吨
3. **技术规格字段化完整且可执行** — 规格项≥8项（TS-01~10），每项含参数/单位/标准值/公差或限值/检测方法/关键等级；覆盖吸收倍率、保水率、粒径分布、残留单体等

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

- 本地安装：`cp -r xpert-skills/7709037519274430244 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037519274430244/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
