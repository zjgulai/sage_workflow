---
name: xpert-7709037530175377171
description: " 触发：生成经营分析结论、经营损益分析工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037530175377171"
  s2: "经营损益分析工作流"
  s3: "生成经营分析结论"
  experts: ["AGT-003", "AGT-041"]
  source: xpert-answer-pack
---
# 生成经营分析结论

> 二级工作流「经营损益分析工作流」· 三级任务「生成经营分析结论」· tid `7709037530175377171` · 隶属专家 AGT-003, AGT-041 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **经营总览与核心指标** — 营业收入/成本/毛利/费用/净利/净利率本月值、环比、同比、预算达成率
2. **渠道经营分析** — 5渠道收入/毛利/费用/净利+判定（增长驱动/高费用拖累/异常波动/平稳运营）
3. **品类经营分析** — 6品类SKU加总+收缩/库存风险/预算未达标/高增长/平稳判定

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

- 本地安装：`cp -r xpert-skills/7709037530175377171 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037530175377171/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
