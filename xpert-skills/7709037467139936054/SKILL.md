---
name: xpert-7709037467139936054
description: " 触发：评估违规影响范围、商品与内容治理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467139936054"
  s2: "商品与内容治理工作流"
  s3: "评估违规影响范围"
  experts: ["AGT-045", "AGT-022"]
  source: xpert-answer-pack
---
# 评估违规影响范围

> 二级工作流「商品与内容治理工作流」· 三级任务「评估违规影响范围」· tid `7709037467139936054` · 隶属专家 AGT-045, AGT-022 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **同款链接波及清点正确** — BS-300同款全部在售链接=7个：L-8842违规本体+L-8851/L-8903旗舰店规格变体+L-9017京东国际自营+AMZ-BS300-US亚马逊+BB-WEB-300独立站变体页+TT-BS300-US TikTok美区店，覆盖…
2. **供应商维度波及识别正确** — 以SKU供货关系判定：SUP-07温州绿源日化供货BS-300/BS-310/FW-80，除本体外BS-310与FW-80计入间接波及；其余供应商SKU不因供应商路径波及
3. **同类目相似度判定与阈值应用正确** — 同类目「婴童洗护/清洁护理」内相似度≥60计间接类目波及：BS-310=68/BS-320=74/CM-50=85；45~60属疑似：LB-80=48；<60不类目波及：FW-80=58；≥80为类目高危关联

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

- 本地安装：`cp -r xpert-skills/7709037467139936054 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467139936054/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
