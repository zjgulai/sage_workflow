---
name: xpert-7709037446717869860
description: " 触发：配置品类资源预算、品类战略规划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446717869860"
  s2: "品类战略规划工作流"
  s3: "配置品类资源预算"
  experts: ["AGT-008", "AGT-007"]
  source: xpert-answer-pack
---
# 配置品类资源预算

> 二级工作流「品类战略规划工作流」· 三级任务「配置品类资源预算」· tid `7709037446717869860` · 隶属专家 AGT-008, AGT-007 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **三池总额与预算体系口径正确** — 准确遵循BUD-01~03口径：2026总预算=4,800.00万CNY（Pool A备货采买2,610.00万、Pool B营销广告1,500.00万、Pool C新品研发认证690.00万，三池独立不挪用），统一采用分段递减边际净贡献R…
2. **历史惯性方案与规则扣减复算准确** — 准确按Pool A×1.16、Pool B×1.20、Pool C×1.38复算惯性方案8×3配额（合计4,800.00万），并精准算得毛边际贡献4,167.75万、OverCap无效溢出114.20万、规则违约扣减64.58万、最终净贡献…
3. **边际ROI弹性优化唯一最优解准确** — 求得满足BUD-01~07全约束的全球唯一最优配置（A/B/C/合计）：C01=500/270/175(945)、C02=500/220/30(750)、C03=460/270/85(815)、C04=350/280/105(735)、C0…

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

- 本地安装：`cp -r xpert-skills/7709037446717869860 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446717869860/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
