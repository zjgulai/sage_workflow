---
name: xpert-7709037509586030378
description: " 触发：识别客户生命周期阶段、客户生命周期运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509586030378"
  s2: "客户生命周期运营工作流"
  s3: "识别客户生命周期阶段"
  experts: ["AGT-034"]
  source: xpert-answer-pack
---
# 识别客户生命周期阶段

> 二级工作流「客户生命周期运营工作流」· 三级任务「识别客户生命周期阶段」· tid `7709037509586030378` · 隶属专家 AGT-034 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **观察池与口径正确** — 按WR-01剔除已注销CU-081/CU-082得观察池80名；明确仅已完成订单计入R/F/M（附件02的440笔中已完成428、已退款12不计入）
2. **RFM计算与分档正确** — 以基准日2025-12-01回看近12个月聚合R/F/M并按WR-03分档：抽查CU-049 R=97/F=4/M=$624（R分1/F分3/M分4→综合分8）；CU-001 R=15/F=5/M=$242（5/3/2→10）；CU-008…
3. **衰退斜率与快照复算正确** — 按WR-04以附件03快照计算斜率=综合分(11月末)-综合分(8月末)并分档（≥0→0档/-3~-1→1档/≤-4→2档）：CU-049 12→8=-4→2档、CU-055 13→9=-4→2档、CU-016 12→11=-1→1档、CU…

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

- 本地安装：`cp -r xpert-skills/7709037509586030378 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509586030378/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
