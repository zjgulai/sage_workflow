---
name: xpert-7709037509498375972
description: " 触发：发布门店排班计划、门店排班与工时工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509498375972"
  s2: "门店排班与工时工作流"
  s3: "发布门店排班计划"
  experts: ["AGT-004", "AGT-025"]
  source: xpert-answer-pack
---
# 发布门店排班计划

> 二级工作流「门店排班与工时工作流」· 三级任务「发布门店排班计划」· tid `7709037509498375972` · 隶属专家 AGT-004, AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **跨时区14天提前预告校验准确** — 按门店本地冬令时（PST=UTC-8 / EST=UTC-5）核对2025-12-08 17:00截止红线：判定NY-P01（12-08 16:40 EST，-0.33h）与LA-P01（12-08 16:55 PST，-0.08h，不可按…
2. **Predictability Pay分档与金额复算准确** — CHG-01~10逐单提前量、变动工时与USD金额100%可复算：CHG-01=$24.00、CHG-02=$56.00、CHG-03=$22.00、CHG-04=$144.00、CHG-05/06/07=$0.00、CHG-08=$23.…
3. **豁免真伪判定与反豁免红线正确** — 准确判定CHG-05（E1员工主动书面换班）、CHG-06（E2自愿认领Open Shift）、CHG-07（E3偏移+15min且Δh=0）三笔豁免成立（$0.00）；准确拦截CHG-08（E06店长代改时段无书面确认）判定豁免不成立并计…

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

- 本地安装：`cp -r xpert-skills/7709037509498375972 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509498375972/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
