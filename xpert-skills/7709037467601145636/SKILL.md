---
name: xpert-7709037467601145636
description: "业务实验与因果评估工作流是「数据与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖业务假设定义、实验分流配置、指标显著性检验、因果结论判定与实验复盘的全周期因果推断工作，交付可复算、可审计的实验工程与统计结论。 触发：配置实验分流规则、业务实验与因果评估工作流、实验平台运营"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467601145636"
  s2: "业务实验与因果评估工作流"
  s3: "配置实验分流规则"
  experts: ["AGT-035"]
  source: xpert-answer-pack
---
# 配置实验分流规则

> 二级工作流「业务实验与因果评估工作流」· 三级任务「配置实验分流规则」· tid `7709037467601145636` · 隶属专家 AGT-035 · 状态 ready

## 技能说明

业务实验与因果评估工作流是「数据与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖业务假设定义、实验分流配置、指标显著性检验、因果结论判定与实验复盘的全周期因果推断工作，交付可复算、可审计的实验工程与统计结论。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **分流机制配置正确** — 12个实验均须判定用户ID/设备ID；双端、独立站或登录态实验必须用户ID，仅APP预登录可设备ID；N08必须识别为暂缓
2. **分组比例与桶宽闭合正确** — 对照组+实验组比例必须为100%；目标曝光比例×10000必须等于申请桶宽；N09的1000桶宽与15%曝光不匹配
3. **bucket冲突识别与重映射正确** — N03、N04、N05、N06、N07、N08与在跑占用直接冲突；最终重映射8个且190组两两重叠为0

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

- 本地安装：`cp -r xpert-skills/7709037467601145636 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467601145636/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
