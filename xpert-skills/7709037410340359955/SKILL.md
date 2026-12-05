---
name: xpert-7709037410340359955
description: "零售产品需求与发布工作流是「产品管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从业务需求分析、需求说明、开发跟踪、验收到发布的全链路，编排原子Skill并交付可追溯的产品交付物。 触发：编写产品需求说明、零售产品需求与发布工作流、商品经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037410340359955"
  s2: "零售产品需求与发布工作流"
  s3: "编写产品需求说明"
  experts: ["AGT-009", "AGT-006"]
  source: xpert-answer-pack
---
# 编写产品需求说明

> 二级工作流「零售产品需求与发布工作流」· 三级任务「编写产品需求说明」· tid `7709037410340359955` · 隶属专家 AGT-009, AGT-006 · 状态 ready

## 技能说明

零售产品需求与发布工作流是「产品管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从业务需求分析、需求说明、开发跟踪、验收到发布的全链路，编排原子Skill并交付可追溯的产品交付物。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **PRD必备章节完整性（RD-01）** — PRD含RD-01规定的10个章节：概述背景/用户场景/功能需求/规则参数/成本负债测算/迁移兼容/合规风控/验收标准/风险依赖/版本记录，无缺漏
2. **需求溯源标注正确（RD-02）** — 每条功能需求标注来源编号（OPS-/RUL-/VOC-/CMP-/FIN-），且来源与附件数据可对应
3. **负债控制目标满足（RD-03）** — 测算显示二期后积分负债年净增速≤10%且年核销率≥25%：净增=发放2.604-核销0.66-过期1.60=0.344亿→7.1%；核销率=0.66÷2.604=25.3%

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

- 本地安装：`cp -r xpert-skills/7709037410340359955 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037410340359955/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
