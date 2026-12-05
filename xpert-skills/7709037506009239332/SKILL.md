---
name: xpert-7709037506009239332
description: " 触发：核验客服政策口径、客服知识与话术工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037506009239332"
  s2: "客服知识与话术工作流"
  s3: "核验客服政策口径"
  experts: ["AGT-036", "AGT-039"]
  source: xpert-answer-pack
---
# 核验客服政策口径

> 二级工作流「客服知识与话术工作流」· 三级任务「核验客服政策口径」· tid `7709037506009239332` · 隶属专家 AGT-036, AGT-039 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **批次范围与存量条目索引完整性** — 正确识别2026-03政策更新批次共42条存量客服话术与知识条目，逐条使用条目编号、渠道、载体类型、类目、责任组、最近更新日、生效前后工单量、平均订单金额和证据位置建立索引，无遗漏、无重复、无串项。
2. **退货窗口核验与恰压线分级** — 正确识别退货窗口偏差9条，其中轻微4条、重大3条、阻断2条；退货一致33条；最大绝对偏差1至3天为轻微、4至7天为重大、超过7天或写成不支持退货为阻断。
3. **质保承诺核验与旧质保阻断识别** — 正确识别质保承诺偏差9条，其中轻微4条、重大3条、阻断2条；质保一致33条；偏差15天为轻微恰压线，30天为重大恰压线，偏差超过30天且生效后仍使用为阻断。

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

- 本地安装：`cp -r xpert-skills/7709037506009239332 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037506009239332/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
