---
name: xpert-7709037424760606518
description: "承运商管理工作流是「供应链与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖承运商准入评估、服务等级协议管理、季度绩效考核、异常索赔处理与货量分配优化的全生命周期管理。 触发：核验承运商经营资质、承运商管理工作流、物流履约专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037424760606518"
  s2: "承运商管理工作流"
  s3: "核验承运商经营资质"
  experts: ["AGT-019", "AGT-020"]
  source: xpert-answer-pack
---
# 核验承运商经营资质

> 二级工作流「承运商管理工作流」· 三级任务「核验承运商经营资质」· tid `7709037424760606518` · 隶属专家 AGT-019, AGT-020 · 状态 ready

## 技能说明

承运商管理工作流是「供应链与履约」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖承运商准入评估、服务等级协议管理、季度绩效考核、异常索赔处理与货量分配优化的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核验口径、状态词与统计分母定义正确** — 以2025-11-15为唯一时间基准日；统计分母为5个审查案件（3个新准入+2个扩项），不按证照行数替代；项目状态与案件状态区分，案件状态优先级为不通过>限期补正>条件通过>通过
2. **多国证照体系异构映射正确** — 将马来西亚SSAT商用运输登记、泰国DLT道路运输许可、越南营业执照+道路运输许可分别映射到平台矩阵A2；不得因证照名称不同判缺，也不得只看名称相似而忽略许可地域和运输范围
3. **有效期边界与跨历法换算正确** — 泰国DLT佛历日期按DD/MM/BE换算且BE-543：NTH-02的15/12/2568=2025-12-15，距基准日30天，按“第30日含当日”判有效；XMT-04泰国合作方20/05/2569=2026-05-20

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

- 本地安装：`cp -r xpert-skills/7709037424760606518 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037424760606518/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
