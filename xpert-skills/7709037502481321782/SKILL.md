---
name: xpert-7709037502481321782
description: " 触发：复核商家申诉材料、商家风险治理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037502481321782"
  s2: "商家风险治理工作流"
  s3: "复核商家申诉材料"
  experts: ["AGT-050", "AGT-044"]
  source: xpert-answer-pack
---
# 复核商家申诉材料

> 二级工作流「商家风险治理工作流」· 三级任务「复核商家申诉材料」· tid `7709037502481321782` · 隶属专家 AGT-050, AGT-044 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **批次范围与案件索引完整性** — 正确识别2025-12批次共36件申诉，逐案使用申诉编号、商户ID、违规类型、原判措施和材料包编号建立索引，无遗漏、无重复、无串案。
2. **申诉时效核对准确性** — 按原判通知日D0起算7个自然日，正确得出期限内31件、逾期5件；明确D7有效、D8逾期，并识别D7边界8件、D8边界2件。
3. **原判证据充分性审查** — 按完整性0-40、真实性0-30、关联性0-30复核原判证据，正确识别充分26件、基本充分3件、不充分7件，并标出2件致命缺陷。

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

- 本地安装：`cp -r xpert-skills/7709037502481321782 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037502481321782/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
