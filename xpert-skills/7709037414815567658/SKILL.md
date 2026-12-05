---
name: xpert-7709037414815567658
description: " 触发：核验商品检验报告、商品质量标准工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037414815567658"
  s2: "商品质量标准工作流"
  s3: "核验商品检验报告"
  experts: ["AGT-018"]
  source: xpert-answer-pack
---
# 核验商品检验报告

> 二级工作流「商品质量标准工作流」· 三级任务「核验商品检验报告」· tid `7709037414815567658` · 隶属专家 AGT-018 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **要素完整性核查覆盖完整性** — 8份报告全部执行RV-01七要素核查，输出逐项明细；IR-2025-1211签章日期缺失判为要素缺失判例（签章人齐全不抵缺日期）
2. **检验依据效力判定正确** — IR-2025-1192引用GB 10765-2010已废止（被GB 10765-2021代替）→依据过期判例不通过、按现行版本重新送检；其余7份引用现行有效版本通过
3. **检测项目覆盖比对正确** — 对照附件04必检项目：IR-2025-1205（辅食6项必检）缺维生素C、IR-2025-1241（纸尿裤7项必检）缺真菌菌落总数→项目缺失判例各不通过；其余6份覆盖完整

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

- 本地安装：`cp -r xpert-skills/7709037414815567658 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037414815567658/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
