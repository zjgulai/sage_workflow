---
name: xpert-7709037494034239268
description: " 触发：筛选本地目标商家、本地供给运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037494034239268"
  s2: "本地供给运营工作流"
  s3: "筛选本地目标商家"
  experts: ["AGT-024", "AGT-020"]
  source: xpert-answer-pack
---
# 筛选本地目标商家

> 二级工作流「本地供给运营工作流」· 三级任务「筛选本地目标商家」· tid `7709037494034239268` · 隶属专家 AGT-024, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件03 SR-01~08为准：筛选基准日2026-01-20、期次2026-Q1杭州缺口定向招商、全集=附件02候选商家M-01~M-24共24家、定向依据=附件01网格供给缺口热力；处理顺序=全集圈定→缺口热度判定→网格定向→硬门槛核…
2. **缺口热度判定正确** — 按SR-02对12个网格复算：缺口率=max(0,1-现有商家数×800/月需求单量），缺口评分=0.5×需求指数+0.5×缺口率×100——高热力4格（G-02=82.7/G-05=80.5/G-08=82.7/G-11=81.8，≥70…
3. **网格定向与品类对口正确** — SR-03：高热力网格商家全部入围9家（G-02的M-01/M-07/M-13+G-05的M-02/M-15+G-08的M-03/M-19+G-11的M-08/M-22）；中热力网格商家主营品类须命中本网格缺口品类≥1个——对口6家入候选（…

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

- 本地安装：`cp -r xpert-skills/7709037494034239268 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037494034239268/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
