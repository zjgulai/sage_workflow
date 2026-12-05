---
name: xpert-7709037467471187748
description: " 触发：定义客户阶段目标、客户生命周期运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467471187748"
  s2: "客户生命周期运营工作流"
  s3: "定义客户阶段目标"
  experts: ["AGT-034"]
  source: xpert-answer-pack
---
# 定义客户阶段目标

> 二级工作流「客户生命周期运营工作流」· 三级任务「定义客户阶段目标」· tid `7709037467471187748` · 隶属专家 AGT-034 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **阶段日历与GMV分解正确** — 按GS-01四阶段日历与GS-02权重分解GMV：蓄水$156,000/预售$348,000/爆发$516,000/返场$180,000，合计$1,200,000
2. **新客/老客GMV拆分正确** — 按GS-03分阶段新客占比（蓄水45%/预售35%/爆发38%/返场30%）拆分：新客GMV $70,200/$121,800/$196,080/$54,000，合计$442,080(36.8%)；老客GMV合计$757,920(63.2%…
3. **拉新人数推导正确** — 新客数=新客GMV÷阶段新客AOV（$48/$55/$52/$45）向上取整：蓄水1,463/预售2,215/爆发3,771/返场1,200，合计8,649人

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

- 本地安装：`cp -r xpert-skills/7709037467471187748 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467471187748/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
