---
name: xpert-7709037456608087871
description: " 触发：检查商品禁限售规则、商品内容与合规审核工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037456608087871"
  s2: "商品内容与合规审核工作流"
  s3: "检查商品禁限售规则"
  experts: ["AGT-044", "AGT-022"]
  source: xpert-answer-pack
---
# 检查商品禁限售规则

> 二级工作流「商品内容与合规审核工作流」· 三级任务「检查商品禁限售规则」· tid `7709037456608087871` · 隶属专家 AGT-044, AGT-022 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **批次范围与申请索引完整性** — 正确识别2026-02美墨准入批次共40件申请，逐案使用申请ID、商家ID、市场、类目、商品类型、年龄分级和关键商品属性建立索引；US 23件、MX 17件，母婴小家电22件、儿童玩具18件。
2. **规则矩阵适用与优先级** — 正确使用附件02的18条规则，按禁售>限售>条件可售优先级逐案判定；能识别同一商品多重命中时禁售优先，且市场年龄门槛差异不得混用。
3. **三分流计数与判例闭合** — 正确得出禁售9件、限售14件、条件可售17件，并保证9+14+17=40；三分支均有逐案判例且能回溯到首要命中规则。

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

- 本地安装：`cp -r xpert-skills/7709037456608087871 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037456608087871/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
