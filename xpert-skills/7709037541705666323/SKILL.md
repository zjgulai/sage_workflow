---
name: xpert-7709037541705666323
description: " 触发：计算门店岗位需求、门店排班与工时工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037541705666323"
  s2: "门店排班与工时工作流"
  s3: "计算门店岗位需求"
  experts: ["AGT-004", "AGT-025"]
  source: xpert-answer-pack
---
# 计算门店岗位需求

> 二级工作流「门店排班与工时工作流」· 三级任务「计算门店岗位需求」· tid `7709037541705666323` · 隶属专家 AGT-004, AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **多任务工时动因标准与纯工时复算准确** — 正确引用附件05 M1~M4共12项作业分钟标准并完成63班次纯工时聚合：全区合计651.24h（POS-SA 321.99h / POS-GP 124.47h / POS-RQ 108.67h / POS-BP 96.12h）；分店LA-…
2. **有效工时系数与含缓冲工时转换正确** — 正确执行REQ-02：4.0h付费班次含0.5h带薪休息交接，有效工时利用率87.5%（单人次有效工时3.50h）；理论FTE=纯工时÷3.50，全区含缓冲需求工时=651.24÷0.875=744.27h（LA 282.89h / NY …
3. **REQ-04零星兼岗归并识别与守恒校验通过** — 准确识别全部19个0<raw_fte<0.25非底线专岗班次槽位（NY-P01 12-01/02早班POS-GP各0.67h + SEA-P01 17个早/晚班槽位）设为0人并将纯工时全额并入同店同班POS-SA；另识别1个零需求槽位（SE…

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

- 本地安装：`cp -r xpert-skills/7709037541705666323 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037541705666323/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
