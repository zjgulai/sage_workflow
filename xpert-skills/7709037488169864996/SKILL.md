---
name: xpert-7709037488169864996
description: " 触发：设定经销商销售目标、经销商经营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488169864996"
  s2: "经销商经营工作流"
  s3: "设定经销商销售目标"
  experts: ["AGT-025"]
  source: xpert-answer-pack
---
# 设定经销商销售目标

> 二级工作流「经销商经营工作流」· 三级任务「设定经销商销售目标」· tid `7709037488169864996` · 隶属专家 AGT-025 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **目标设定范围与数据口径完整性** — 正确识别目标年度2026年（基准日2026-01-10）、12家经销商、7大区、6品类、历史依据期2025-01至2025-12共144条月度记录，逐条建立经销商×月份销售索引，确保每店12个月合计=该店近12月销售额、公司合计148,00…
2. **基础目标测算模型执行** — 按附件05口径计算：增长率指数=个体增长率÷公司平均、潜力指数=个体潜力÷公司平均、健康指数H=0.30×毛利率指数+0.20×网点指数+0.25×库存效率指数+0.25×回款指数、综合增长系数K=0.40×增长率指数+0.30×潜力指数+…
3. **挑战目标测算与弹性校验** — 按挑战系数=MIN(MAX(历史同比增长率×0.4,3%),8%)计算挑战目标=ROUND(基础目标×(1+挑战系数),2)；逐家校验挑战隐含增速（挑战目标÷近12月销售额-1）<=MIN(历史增长率×1.6+3pp,25%)。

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

- 本地安装：`cp -r xpert-skills/7709037488169864996 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488169864996/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
