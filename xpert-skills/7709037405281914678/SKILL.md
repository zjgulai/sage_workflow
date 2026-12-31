---
name: xpert-7709037405281914678
description: " 触发：分析直播历史数据、直播策划与排品工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037405281914678"
  s2: "直播策划与排品工作流"
  s3: "分析直播历史数据"
  experts: ["AGT-030", "AGT-033"]
  source: xpert-answer-pack
---
# 分析直播历史数据

> 二级工作流「直播策划与排品工作流」· 三级任务「分析直播历史数据」· tid `7709037405281914678` · 隶属专家 AGT-030, AGT-033 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **分析范围、金额口径与状态词定义正确** — 正确锁定2025-10-25~2025-11-11共14场、复盘基准日2025-11-16、退货快照截至2025-11-15 24:00、金额统一US$；投流状态只用高依赖/关注/均衡，证据强度只用强证据/中等证据/弱证据；百分比与单位效率…
2. **总盘与自然/付费流量拆分计算正确** — 14场合计UV=130700（自然88800、付费41900）、订单4991（自然3864、付费1127）、GMV=US$462957.00；混合转化率3.818669%、自然转化率4.351351%、付费转化率2.689737%；总消耗U…
3. **投流依赖识别与异常场次归因正确** — 按LA-03/08得出高依赖场次L10/L12/L13/L14共4场、关注场次L03/L04/L09/L11共4场、均衡场次L01/L02/L05/L06/L07/L08共6场；至少指出L10付费UV占比46.099291%/ROAS 2.…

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

- 本地安装：`cp -r xpert-skills/7709037405281914678 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037405281914678/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
