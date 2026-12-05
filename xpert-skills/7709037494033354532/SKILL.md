---
name: xpert-7709037494033354532
description: "零售产品需求与发布工作流是「产品管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从业务需求分析、需求说明、开发跟踪、验收到发布的全链路，编排原子Skill并交付可追溯的产品交付物。 触发：编写产品需求说明、零售产品需求与发布工作流、商品经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037494033354532"
  s2: "零售产品需求与发布工作流"
  s3: "编写产品需求说明"
  experts: ["AGT-009", "AGT-006"]
  source: xpert-answer-pack
---
# 编写产品需求说明

> 二级工作流「零售产品需求与发布工作流」· 三级任务「编写产品需求说明」· tid `7709037494033354532` · 隶属专家 AGT-009, AGT-006 · 状态 ready

## 技能说明

零售产品需求与发布工作流是「产品管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从业务需求分析、需求说明、开发跟踪、验收到发布的全链路，编排原子Skill并交付可追溯的产品交付物。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **PRD必备章节完整性（RD-01）** — PRD含RD-01规定的10个章节：产品概述/现状问题/目标KPI/规则现状与改造点/功能需求/拆合单规则逻辑/接口依赖/数据兼容/验收标准/风险灰度，无缺漏
2. **需求溯源标注正确（RD-02）** — 每条功能需求标注来源编号（CUR-/CS-/COST-/OPS-/SYS-），且来源与附件数据可对应
3. **KPI目标量化且基线正确（RD-03）** — 四项硬KPI齐全且基线引用正确：拆单率18.0%→≤12.0%；合单成功率50.0%→≥70%；合单等待18.2h→≤6h；月均增量物流成本¥203,150→降≥30%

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

- 本地安装：`cp -r xpert-skills/7709037494033354532 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037494033354532/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
