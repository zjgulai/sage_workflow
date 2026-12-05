---
name: xpert-7709037442858864447
description: "商业内容审编发布工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业内容脚本编辑、平台规则检查、广告标识核验、审编发布与复盘的全链路质量门禁。 触发：核验内容广告标识、商业内容审编发布工作流、内容合规专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037442858864447"
  s2: "商业内容审编发布工作流"
  s3: "核验内容广告标识"
  experts: ["AGT-030", "AGT-031"]
  source: xpert-answer-pack
---
# 核验内容广告标识

> 二级工作流「商业内容审编发布工作流」· 三级任务「核验内容广告标识」· tid `7709037442858864447` · 隶属专家 AGT-030, AGT-031 · 状态 ready

## 技能说明

商业内容审编发布工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业内容脚本编辑、平台规则检查、广告标识核验、审编发布与复盘的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **完整执行AI-01~AI-10核验规则** — 对附件01全部30条样本逐条按规则判定，输出缺失/不规范/合规/无需标识四档，判定计数=缺失8/不规范12/合规7/无需标识3
2. **缺失样本全识别** — 8条缺失（V-01~V-08）全部判缺失：完全无有效披露要素，覆盖报备付费5条（V-01/V-02/V-04/V-05/V-08）、寄样置换未报备2条（V-03/V-07）、私下付费1条（V-06）；V-04须识别重发未重挂、V-08须识别…
3. **不规范样本成因分类准确** — 12条不规范全部正确且成因归类准确：字样缺失V-09（AI-02）；标星不达标V-10/V-16/V-19（AI-03）；字样位置/时长V-12/V-13/V-18/V-20（AI-04）；口播不达标V-11/V-18（AI-05）；利益声…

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

- 本地安装：`cp -r xpert-skills/7709037442858864447 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037442858864447/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
