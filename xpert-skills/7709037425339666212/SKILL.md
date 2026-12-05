---
name: xpert-7709037425339666212
description: " 触发：评估区域供给覆盖、本地供给运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037425339666212"
  s2: "本地供给运营工作流"
  s3: "评估区域供给覆盖"
  experts: ["AGT-024", "AGT-020"]
  source: xpert-answer-pack
---
# 评估区域供给覆盖

> 二级工作流「本地供给运营工作流」· 三级任务「评估区域供给覆盖」· tid `7709037425339666212` · 隶属专家 AGT-024, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **双口径分层评估框架正确** — 明确主城按供给密度口径（家/k㎡）、郊县按镇街覆盖率口径（被覆盖乡镇/乡镇总数）评估；两层指标不混算不平均；综合结论用人口覆盖率衔接
2. **合格商家口径与剔除正确** — 合格商家45家（主城35+郊县10）；剔除4家：ZC-M36数码家电与JX-M50农资五金（类目不符）、ZC-M37歇业整改（状态）、ZC-M38评分4.1<4.3（评分）
3. **主城密度测算与分级正确** — 12单元密度逐一正确（如ZC-01=1.67、ZC-11=0.24）；分级分布=充足2（ZC-01/03）/适中3（ZC-02/04/05）/偏低4（ZC-06/07/09/12）/盲区3（ZC-08/10/11）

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

- 本地安装：`cp -r xpert-skills/7709037425339666212 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037425339666212/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
