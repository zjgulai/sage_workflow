---
name: xpert-7709037424865087274
description: " 触发：分析店铺页面转化、店铺页面运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037424865087274"
  s2: "店铺页面运营工作流"
  s3: "分析店铺页面转化"
  experts: ["AGT-022", "AGT-021"]
  source: xpert-answer-pack
---
# 分析店铺页面转化

> 二级工作流「店铺页面运营工作流」· 三级任务「分析店铺页面转化」· tid `7709037424865087274` · 隶属专家 AGT-022, AGT-021 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **漏斗口径与数据勾稽正确** — 明确五环节定义与嵌套口径：F0首页曝光→F1商详进入→F2加购→F3下单→F4支付，会话级首次触点归因、严格嵌套F_{i+1}⊆F_i；总曝光1,860,000=V1旧版868,000（09-01~14）+V2新版992,000（09-15…
2. **逐级转化率与累计转化计算正确** — 点击率21.2%（394,900/1,860,000）、加购率40.0%（157,820/394,900）、下单率58.6%（92,496/157,820）、支付率80.1%（74,063/92,496）、累计转化4.0%（74,063/1…
3. **版本对照分析正确且口径声明完整** — V2较V1：点击率20.2%→22.2%（+2.0pp）、加购率38.9%→40.8%（+1.9pp）、下单率57.9%→59.1%（+1.2pp）、支付率79.6%→80.4%（+0.8pp）、累计3.6%→4.3%（+0.7pp）；指出…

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

- 本地安装：`cp -r xpert-skills/7709037424865087274 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037424865087274/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
