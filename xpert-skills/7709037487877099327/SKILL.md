---
name: xpert-7709037487877099327
description: "商品与内容治理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖平台商品与内容违规从线索核验、证据确认、处置决策到审批提交与留痕的全链路质量门禁。 触发：核验内容违规证据、商品与内容治理工作流、内容审核专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037487877099327"
  s2: "商品与内容治理工作流"
  s3: "核验内容违规证据"
  experts: ["AGT-045", "AGT-022"]
  source: xpert-answer-pack
---
# 核验内容违规证据

> 二级工作流「商品与内容治理工作流」· 三级任务「核验内容违规证据」· tid `7709037487877099327` · 隶属专家 AGT-045, AGT-022 · 状态 ready

## 技能说明

商品与内容治理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖平台商品与内容违规从线索核验、证据确认、处置决策到审批提交与留痕的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **差评甄别与宣称点提取完整** — 15条差评逐条甄别：剔除RV-13物流时效、RV-14包装破损/售后体验2条不涉宣称指控；13条有效差评提取14条宣称点记录，合并为11个宣称点CP-01~CP-11；RV-11同时指控CP-06与CP-04、CP-01被RV-01/RV-…
2. **四源宣称归集准确** — 11个宣称点归源至附件02四源：主图CP-01/03/06/10、标题CP-01/02、详情页CP-01/02/03/04/06/07/08/09、话术CP-01/04/05/08/09/10；CP-05仅见于话术FAQ-07页面无此宣称；…
3. **宣称性质定性正确** — 按FR-01~03定性：客观事实型8点（CP-01/02/03/05/06/08/09/10）、客观+主观混合1点（CP-04）、绝对化无据1点（CP-07）、无宣称可定性1点（CP-11）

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

- 本地安装：`cp -r xpert-skills/7709037487877099327 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037487877099327/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
