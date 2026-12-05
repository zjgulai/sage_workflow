---
name: xpert-7709037543706365715
description: " 触发：匹配交易处置规则、交易反欺诈工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037543706365715"
  s2: "交易反欺诈工作流"
  s3: "匹配交易处置规则"
  experts: ["AGT-050", "AGT-044"]
  source: xpert-answer-pack
---
# 匹配交易处置规则

> 二级工作流「交易反欺诈工作流」· 三级任务「匹配交易处置规则」· tid `7709037543706365715` · 隶属专家 AGT-050, AGT-044 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **场景路由与统一口径正确** — 明确队列120笔=跨境三通道108笔（保税33/直邮29/跨境支付46）+国内对照12笔，含14笔判例工程样本；金额统一按附件02汇率折人民币比较阈值，原币保留备查
2. **制裁红线判定正确** — RC-02命中15笔全部L5：国别制裁命中（朝鲜/伊朗/叙利亚/缅甸/委内瑞拉/古巴示例子集）与个人名单命中均触发，国别命中不要求个人命中
3. **禁运品类×管制国矩阵判定正确** — RC-03命中10笔：收货国∈管制国（含制裁国并集）→L4拦截2笔，非管制国→L3人工复核8笔；禁运品类集6类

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

- 本地安装：`cp -r xpert-skills/7709037543706365715 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037543706365715/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
