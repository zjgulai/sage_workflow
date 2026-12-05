---
name: xpert-7709037487877132095
description: " 触发：筛选本地目标商家、本地供给运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037487877132095"
  s2: "本地供给运营工作流"
  s3: "筛选本地目标商家"
  experts: ["AGT-024", "AGT-020"]
  source: xpert-answer-pack
---
# 筛选本地目标商家

> 二级工作流「本地供给运营工作流」· 三级任务「筛选本地目标商家」· tid `7709037487877132095` · 隶属专家 AGT-024, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **候选池与双赛道口径正确** — 候选池=40家：连锁赛道18家（贝优佳6店/妈咪宝贝坊5店/爱婴岛4店/婴知岛3店）+精品赛道22家；保底单量门槛分赛道（连锁≥300单/月、精品≥120单/月，取附件04近3月月均值）；数据源=附件01主数据+附件03区位+附件04台账+…
2. **一票否决KO判定正确** — KO-1~KO-4先于评分：KO-1资质（附件01：A07食品经营许可过期未续、B12经营范围缺食品类目）；KO-2合规（附件04：B17未结案食安投诉）；KO-3竞业（附件05：A12竞独剩余136天>90天）；KO-4保底单量（附件04…
3. **五维权重与子项分档映射正确** — 维度权重=履约D1 30%+供给D2 25%+区位D3 20%+健康D4 15%+条款D5 10%；维度内子项权重=D1(0.5/0.3/0.2)、D2(0.4/0.4/0.2)、D3(0.6/0.4)、D4(0.5/0.3/0.2)、D5…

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

- 本地安装：`cp -r xpert-skills/7709037487877132095 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037487877132095/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
