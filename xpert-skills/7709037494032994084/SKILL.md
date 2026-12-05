---
name: xpert-7709037494032994084
description: " 触发：配置门店促销价格、门店促销执行工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037494032994084"
  s2: "门店促销执行工作流"
  s3: "配置门店促销价格"
  experts: ["AGT-026", "AGT-025"]
  source: xpert-answer-pack
---
# 配置门店促销价格

> 二级工作流「门店促销执行工作流」· 三级任务「配置门店促销价格」· tid `7709037494032994084` · 隶属专家 AGT-026, AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **冲突检测覆盖与合并分级正确** — 按TPC-09①~⑩顺序对全部48行逐行检测；行级命中16条；按（类型×SKU）合并为10项且分级=阻断级6/复核级4；阻断6项=伪促销CF-37/重复CF-13+CF-14/日期越界CF-41~44/门店日历CF-48/毛利击穿CF-04…
2. **价格红线判定正确** — CF-37伪促销（早市135.00≥日常价129.00）剔除；CF-04毛利击穿（闪购205.00元毛利率-4.88%，成本215.00）剔除；同时不误判贴线合规项：SKU-002闪购209.00元毛利率5.26%≥5%通过、SKU-001…
3. **跨时段价格衔接检测正确** — 倒挂=CF-10午市92.00>早市89.00，修正为89.00元与早市持平（最小改动）；异常跳变=CF-28晚市44.00→闪购34.90降幅20.7%>15%，提交豁免审批且给出未签批fallback修正价37.40元（=44.00×0…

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

- 本地安装：`cp -r xpert-skills/7709037494032994084 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037494032994084/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
