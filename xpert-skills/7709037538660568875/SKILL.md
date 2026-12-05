---
name: xpert-7709037538660568875
description: "商业内容审编发布工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业内容脚本编辑、平台规则检查、广告标识核验、审编发布与复盘的全链路质量门禁。 触发：核验内容广告标识、商业内容审编发布工作流、内容合规专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037538660568875"
  s2: "商业内容审编发布工作流"
  s3: "核验内容广告标识"
  experts: ["AGT-030", "AGT-031"]
  source: xpert-answer-pack
---
# 核验内容广告标识

> 二级工作流「商业内容审编发布工作流」· 三级任务「核验内容广告标识」· tid `7709037538660568875` · 隶属专家 AGT-030, AGT-031 · 状态 ready

## 技能说明

商业内容审编发布工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商业内容脚本编辑、平台规则检查、广告标识核验、审编发布与复盘的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **完整执行XB-01~XB-10核验规则** — 对附件01全部32条样本逐条按规则判定，输出缺失/不规范/合规/无需标识四档，判定计数=缺失9/不规范10/合规8/无需标识5
2. **缺失样本全识别** — 9条缺失（X-01~X-09）全部判缺失：应披露但完全无有效披露，覆盖付费推广5/赠品合作2/佣金带货1/员工返利1四类合作性质
3. **不规范样本分类准确** — 10条不规范全部正确：位置/时点不达标7条（X-11/X-13/X-14/X-15/X-16/X-17/X-19）、认可标签不充分2条（X-10/X-12）、语言不一致1条（X-18）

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

- 本地安装：`cp -r xpert-skills/7709037538660568875 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037538660568875/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
