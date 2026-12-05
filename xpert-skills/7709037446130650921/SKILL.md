---
name: xpert-7709037446130650921
description: " 触发：评估商品安全风险、商品安全事件与召回工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446130650921"
  s2: "商品安全事件与召回工作流"
  s3: "评估商品安全风险"
  experts: ["AGT-018", "AGT-044"]
  source: xpert-answer-pack
---
# 评估商品安全风险

> 二级工作流「商品安全事件与召回工作流」· 三级任务「评估商品安全风险」· tid `7709037446130650921` · 隶属专家 AGT-018, AGT-044 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估范围与标准口径正确** — 明确基准日2026-11-20、数据窗口2025-11-01~2026-10-31、18款SKU、29个候选部件；采用GB 6675.1-2025与GB 6675.2-2025；说明小零件试验器内径31.7mm、斜底深度25.4~57.1m…
2. **危害识别完整且部件分类正确** — 逐一覆盖29个部件；正确列示尺寸、材质、形状、触达类型（loose/detachable/enclosed/integral）、完全入筒结果、严重度S；识别24个入筒部件和5个不入筒部件
3. **可拆卸概率Pd推导正确** — 按RULE-07计算Pd：松散件=1、一体件=1e-6、其余取max(det/(10×30),释放力地板值)；正确映射D1~D5；能解释滥用观测率与释放力地板值的取值逻辑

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

- 本地安装：`cp -r xpert-skills/7709037446130650921 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446130650921/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
