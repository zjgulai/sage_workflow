---
name: xpert-7709037534776430377
description: "商品生命周期管理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品从导入、成长期、成熟期到衰退/退出的全生命周期阶段判定、目标设定、退出方案制定与归档的全链路管理。 触发：设定商品阶段目标、商品生命周期管理工作流、商品生命周期专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037534776430377"
  s2: "商品生命周期管理工作流"
  s3: "设定商品阶段目标"
  experts: ["AGT-017"]
  source: xpert-answer-pack
---
# 设定商品阶段目标

> 二级工作流「商品生命周期管理工作流」· 三级任务「设定商品阶段目标」· tid `7709037534776430377` · 隶属专家 AGT-017 · 状态 ready

## 技能说明

商品生命周期管理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品从导入、成长期、成熟期到衰退/退出的全生命周期阶段判定、目标设定、退出方案制定与归档的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **生命周期阶段迁移判定完整且口径正确** — 12个SKU均须完成M1~M4四判据判定，共48项；通过46项、未通过2项；成熟期10个、成长期2个（S06、S09），不得跳过任一判据或用单一指标替代
2. **边界判例处理正确** — S03上市恰满12个月按通过判定、S10复购率恰=25%按通过判定、S06 Q4同比恰=15%按增速未放缓判定未通过、S09上市11个月未满12个月
3. **增速钳制规则正确** — 成熟期SKU草稿增速按[-3%,+8%]钳制；5个触发上限钳制、2个恰在+8%边界未钳制、3个未钳制；钳制动作须留痕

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

- 本地安装：`cp -r xpert-skills/7709037534776430377 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037534776430377/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
