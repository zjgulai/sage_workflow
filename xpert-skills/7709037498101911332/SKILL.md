---
name: xpert-7709037498101911332
description: " 触发：监控实验运行质量、业务实验与因果评估工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037498101911332"
  s2: "业务实验与因果评估工作流"
  s3: "监控实验运行质量"
  experts: ["AGT-035"]
  source: xpert-answer-pack
---
# 监控实验运行质量

> 二级工作流「业务实验与因果评估工作流」· 三级任务「监控实验运行质量」· tid `7709037498101911332` · 隶属专家 AGT-035 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **并行实验范围与流量域索引完整性** — 正确识别APP商品详情-交易主链路内并行运行12个实验，逐实验使用实验ID、名称、场景、owner、业务优先级、计划流量%、配置流量%、主指标、护栏指标、最低清洁样本和处置约束建立索引，无遗漏、无重复、无串行实验误并入。
2. **用户×实验分配矩阵与计数闭合** — 正确构建200×12用户实验分配矩阵，分配记录524行，实验暴露分配总数524，分配计数勾稽差0；人均并行2.620000个实验。
3. **互斥污染pair复算与分级准确性** — 正确复算16对互斥规则pair：高污染7对、中污染2对、低污染2对、无污染5对；每对给出重叠用户、重叠系数、期望重叠用户、重叠lift和污染等级，分级计数闭合。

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

- 本地安装：`cp -r xpert-skills/7709037498101911332 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037498101911332/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
