---
name: xpert-7709037534777626409
description: " 触发：监控跨境物流节点、国际履约工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037534777626409"
  s2: "国际履约工作流"
  s3: "监控跨境物流节点"
  experts: ["AGT-019", "AGT-020"]
  source: xpert-answer-pack
---
# 监控跨境物流节点

> 二级工作流「国际履约工作流」· 三级任务「监控跨境物流节点」· tid `7709037534777626409` · 隶属专家 AGT-019, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **清关监控范围与节点事件台账完整性** — 正确识别本监控期2026-02-01至2026-04-15共74天、6条跨境走廊、48票批次、96个清关节点事件（每票出口清关+进口清关各1条）、105行HS复核商品行，逐条使用节点单号、批次号、走廊、目的国、运输方式、节点类型、申报/放行…
2. **单证齐备性核验与分级判定** — 按走廊×节点类型执行必备单证清单，单证齐备率=齐备单证数÷必备单证数保留6位小数；=100%判单证齐备、≥80%且<100%判单证基本齐备、<80%判单证缺失（恰压线按低档）；CG26-0018与CG26-0039判单证缺失（0.71428…
3. **查验滞留判定与目的国阈值执行** — 按目的国执行查验滞留阈值（美国72h、德国96h、英国96h、澳大利亚120h、日本48h）：查验时长>阈值判滞留超时、恰=阈值判查验正常、无查验判无查验；滞留超时4次（CG26-0006美国出口84.0h>72h、CG26-0022德国进…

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

- 本地安装：`cp -r xpert-skills/7709037534777626409 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037534777626409/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
