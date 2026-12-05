---
name: xpert-7709037514233204521
description: "零售产品需求与发布工作流是「产品管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从业务需求分析、需求说明、开发跟踪、验收到发布的全链路，编排原子Skill并交付可追溯的产品交付物。 触发：编写产品需求说明、零售产品需求与发布工作流、商品经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037514233204521"
  s2: "零售产品需求与发布工作流"
  s3: "编写产品需求说明"
  experts: ["AGT-009", "AGT-006"]
  source: xpert-answer-pack
---
# 编写产品需求说明

> 二级工作流「零售产品需求与发布工作流」· 三级任务「编写产品需求说明」· tid `7709037514233204521` · 隶属专家 AGT-009, AGT-006 · 状态 ready

## 技能说明

零售产品需求与发布工作流是「产品管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从业务需求分析、需求说明、开发跟踪、验收到发布的全链路，编排原子Skill并交付可追溯的产品交付物。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **PRD必备章节完整性（REQ-01）** — PRD含REQ-01规定的10个章节：背景与现状/目标与衡量指标/用户分群与触达策略/功能需求清单/频控规则设计/落地页路由规范/通道与成本测算/数据埋点与验收指标/风险与依赖/里程碑与版本记录，无缺漏
2. **需求溯源标注正确（REQ-02）** — 每条功能需求标注来源编号（BIZ-/USR-/OPS-/CMP-/REG-/COST-），且来源与附件数据可对应
3. **频控规则硬约束（REQ-04）** — 营销类≤2条/日且≤8条/周；全部类型合计≤4条/日；静默时段22:00~08:00禁发营销类；频控支持分群差异化配置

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

- 本地安装：`cp -r xpert-skills/7709037514233204521 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037514233204521/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
