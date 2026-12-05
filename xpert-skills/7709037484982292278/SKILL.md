---
name: xpert-7709037484982292278
description: "供应商寻源工作流是“采购与供应链”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“品类开发或补货需求触发”启动，编排原子Skill并交付“形成可审计的候选供应商清单与推荐结论”。 触发：比较供应商报价条件、供应商寻源工作流、采购专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037484982292278"
  s2: "供应商寻源工作流"
  s3: "比较供应商报价条件"
  experts: ["AGT-014", "AGT-007"]
  source: xpert-answer-pack
---
# 比较供应商报价条件

> 二级工作流「供应商寻源工作流」· 三级任务「比较供应商报价条件」· tid `7709037484982292278` · 隶属专家 AGT-014, AGT-007 · 状态 ready

## 技能说明

供应商寻源工作流是“采购与供应链”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“品类开发或补货需求触发”启动，编排原子Skill并交付“形成可审计的候选供应商清单与推荐结论”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件01为准：物料=FW-80湿巾复合包装卷膜、年用量24,000卷、采购计划=首批12,000卷+后续3批各4,000卷、目标成本TCO-ANN≤¥5.80/卷、基准日2025-11-01；对3家供应商完整评估
2. **门槛判定正确** — G1~G6判定：SUP-C天成高分子落选（首个未过门槛G1报价有效期2025-12-31<2026-01-31，另G4产能2,500<3,000亦未过）；SUP-A/SUP-B全部通过（G2 MOQ=12,000恰为首批量边界、G3交期38…
3. **口径换算公式正确** — 含税单价=裸价×1.13；单位运费=0.012m³×线路运价（东莞62/绍兴30/苏州33元/m³按体积计费）；含税到岸价=含税单价+单位运费；占用净天数D=预付比例×交期−尾款比例×账期；资金成本/卷=含税到岸价×6.0%×D/365；T…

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

- 本地安装：`cp -r xpert-skills/7709037484982292278 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037484982292278/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
