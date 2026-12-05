---
name: xpert-7709037448731741995
description: " 触发：解析商品适用标准、商品质量标准工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037448731741995"
  s2: "商品质量标准工作流"
  s3: "解析商品适用标准"
  experts: ["AGT-018"]
  source: xpert-answer-pack
---
# 解析商品适用标准

> 二级工作流「商品质量标准工作流」· 三级任务「解析商品适用标准」· tid `7709037448731741995` · 隶属专家 AGT-018 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **解析口径与范围正确** — 以附件01为准：解析对象=24个SKU（6品类×4）；基准日2026-05-20；适用判定按产品真实属性（食品/化妆品/一次性卫生用品/玩具/承重出行/有机）；已废止标准不进入适用集；全量覆盖24个SKU
2. **SKU适用标准映射正确** — 117对映射正确：纸尿裤各3项（GB/T 28004.1-2021+GB 15979-2024+企标DP01）；奶粉按月龄段映射GB 10765/10766/10767-2021+GB 2760-2024+GB 7718-2011+GB 7…
3. **版本效期核查正确** — 54项标准按基准日2026-05-20判定：现行36项、即将实施7项（GB 7718-2025/6675.1~4-2025/14748-2025-T/35270-2024）、已废止11项；适用集40项=现行33+即将实施7；已废止11项列举…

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

- 本地安装：`cp -r xpert-skills/7709037448731741995 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037448731741995/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
