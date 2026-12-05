---
name: xpert-7709037511327633206
description: " 触发：编写商品详情文案、商品内容与合规审核工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037511327633206"
  s2: "商品内容与合规审核工作流"
  s3: "编写商品详情文案"
  experts: ["AGT-044", "AGT-022"]
  source: xpert-answer-pack
---
# 编写商品详情文案

> 二级工作流「商品内容与合规审核工作流」· 三级任务「编写商品详情文案」· tid `7709037511327633206` · 隶属专家 AGT-044, AGT-022 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **任务边界与附件使用完整性** — 正确识别本题是美国与欧盟独立站、英语纸尿裤详情页任务；仅使用5份附件；建立6个尺码、48条吸收样本、26条候选宣称、180人次试穿和6个价格SKU的输入索引。
2. **五段式英文文案结构与发布门禁** — S1-S5五段完整，字符数分别为376、422、413、388、472，总字符2071、总词数319；每段恰映射4条可用原子宣称且5/5发布门禁通过。
3. **材质组成与证据范围判定** — 正确核对6项材质组成占比合计100.000000%；识别8条证据中有效3条、限定可用2条、缺失3条；OEKO-TEX仅限topsheet输入材料，FSC仅限fluff pulp。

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

- 本地安装：`cp -r xpert-skills/7709037511327633206 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037511327633206/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
