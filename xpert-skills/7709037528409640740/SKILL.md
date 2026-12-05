---
name: xpert-7709037528409640740
description: "指标体系与经营看板工作流是「数据治理与经营分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖指标口径定义、血缘梳理、看板配置、版本发布的全链路，编排原子Skill并交付可追溯的指标资产。 触发：定义经营指标口径、指标体系与经营看板工作流、经营分析师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037528409640740"
  s2: "指标体系与经营看板工作流"
  s3: "定义经营指标口径"
  experts: ["AGT-045", "AGT-003"]
  source: xpert-answer-pack
---
# 定义经营指标口径

> 二级工作流「指标体系与经营看板工作流」· 三级任务「定义经营指标口径」· tid `7709037528409640740` · 隶属专家 AGT-045, AGT-003 · 状态 ready

## 技能说明

指标体系与经营看板工作流是「数据治理与经营分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖指标口径定义、血缘梳理、看板配置、版本发布的全链路，编排原子Skill并交付可追溯的指标资产。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **候选指标受理筛选（S-01~S-04）完整准确** — 附件01全部24项候选完成初筛：驳回4项（IND-C19/C20违反S-01跨境USD、IND-C21违反S-03主观评分、IND-C22违反S-04临时查数）、合并归并4项（IND-C17/C18/C23/C24按S-02并入主指标）、受…
2. **治理规则合规判定（G-01~G-08）准确** — 16项受理指标逐一判定：直接通过7项（IND-C01/C04/C06/C07/C09/C11/C13）、整改准入7项（IND-C02/C03/C05/C08/C10/C12/C14）、合规驳回2项（IND-C15违反G-08黑盒分、IND-…
3. **历史口径冲突裁定（CF-01~CF-10）完备有据** — 附件04全部10项冲突CF-01~CF-10完成裁定并引用C-01~C-05原则：含CF-01剔预售测试、CF-02效期120d/90d防稀释、CF-03锁定采购成本CNY、CF-04支付起算、CF-05隔离自提、CF-06盘点绝对值禁相抵…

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

- 本地安装：`cp -r xpert-skills/7709037528409640740 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037528409640740/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
