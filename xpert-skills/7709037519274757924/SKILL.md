---
name: xpert-7709037519274757924
description: "零售数据治理工作流是「数据与分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖零售经营数据的标准定义、质量规则、血缘追踪、访问权限分配与审计整改的全周期治理。 触发：分配数据访问权限、零售数据治理工作流、数据治理专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037519274757924"
  s2: "零售数据治理工作流"
  s3: "分配数据访问权限"
  experts: ["AGT-045", "AGT-046"]
  source: xpert-answer-pack
---
# 分配数据访问权限

> 二级工作流「零售数据治理工作流」· 三级任务「分配数据访问权限」· tid `7709037519274757924` · 隶属专家 AGT-045, AGT-046 · 状态 ready

## 技能说明

零售数据治理工作流是「数据与分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖零售经营数据的标准定义、质量规则、血缘追踪、访问权限分配与审计整改的全周期治理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **HR事件驱动范围与事件分类准确** — 完整锁定30个HR事件并正确拆分为入职10、转岗10、离职10；明确本题是入转离职联动权限生命周期治理，不是Q4申请包、季度再认证或新财年集中分配
2. **目标权限基线展开准确** — 按角色×资产×操作基线展开20个活跃账户共73行目标授权，并正确应用外包降级
3. **权限差异决议总账准确** — 目标态与85行现行快照比对后形成50笔变更：新增12、调整14、回收24，回收关联31笔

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

- 本地安装：`cp -r xpert-skills/7709037519274757924 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037519274757924/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
