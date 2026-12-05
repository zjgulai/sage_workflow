---
name: xpert-7709037446130093865
description: "商品生命周期管理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品从导入、成长期、成熟期到衰退/退出的全生命周期阶段判定、目标设定、退出方案制定与归档的全链路管理。 触发：设定商品阶段目标、商品生命周期管理工作流、商品生命周期专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446130093865"
  s2: "商品生命周期管理工作流"
  s3: "设定商品阶段目标"
  experts: ["AGT-017"]
  source: xpert-answer-pack
---
# 设定商品阶段目标

> 二级工作流「商品生命周期管理工作流」· 三级任务「设定商品阶段目标」· tid `7709037446130093865` · 隶属专家 AGT-017 · 状态 ready

## 技能说明

商品生命周期管理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品从导入、成长期、成熟期到衰退/退出的全生命周期阶段判定、目标设定、退出方案制定与归档的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **生命周期阶段判定完整且口径正确** — 10个SKU均须完成阶段判定，共10项；引入期6个、成长期1个、成熟期2个、衰退期1个；W=30为引入期边界、W>78才读动销比
2. **草稿增速规则钳制正确** — 6个新品草稿月均增速按[10%,60%]钳制：BB-N-02由75%钳至60%、BB-N-04由8%钳至10%，触发2个；钳制只改月度分布不改SKU目标总量
3. **目标锚定校验正确** — 新品无历史数据不得以自身历史动销外推；BB-N-05锚定为自身历史外推须作废，改取品类基准目标中位32,000件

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

- 本地安装：`cp -r xpert-skills/7709037446130093865 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446130093865/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
