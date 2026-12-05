---
name: xpert-7709037467471777572
description: " 触发：评估供应商质量体系、供应商准入工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467471777572"
  s2: "供应商准入工作流"
  s3: "评估供应商质量体系"
  experts: ["AGT-014", "AGT-018"]
  source: xpert-answer-pack
---
# 评估供应商质量体系

> 二级工作流「供应商准入工作流」· 三级任务「评估供应商质量体系」· tid `7709037467471777572` · 隶属专家 AGT-014, AGT-018 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **双层评分权重与公式正确** — 明确体系文件审核20%+现场审核80%；综合分=文件审核分×20%+现场审核分×80%；文件层与现场层各自权重合计均为100%
2. **认证证照与婴童标准证据识别完整** — 识别ISO 9001:2015、GOTS Version 7.0、OEKO-TEX STANDARD 100 Product Class I、GB 31701-2015、GB 18401-2010；说明ISO有效且覆盖，GOTS/OEKO仅…
3. **体系文件审核评分与文件缺口勾稽正确** — 五项文件审核得分86/82/84/70/83，权重30/20/25/15/10，贡献25.80/16.40/21.00/10.50/8.30，合计82.00；46项文件中完整33、部分11、缺失2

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

- 本地安装：`cp -r xpert-skills/7709037467471777572 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467471777572/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
