---
name: xpert-7709037494033977124
description: " 触发：评估区域供给覆盖、本地供给运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037494033977124"
  s2: "本地供给运营工作流"
  s3: "评估区域供给覆盖"
  experts: ["AGT-024", "AGT-020"]
  source: xpert-answer-pack
---
# 评估区域供给覆盖

> 二级工作流「本地供给运营工作流」· 三级任务「评估区域供给覆盖」· tid `7709037494033977124` · 隶属专家 AGT-024, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估范围与口径锁定正确** — 评估对象=5个目标城（成都/杭州/武汉/西安/沈阳）+标杆上海；上海仅作COV-08达成率分母不参与排序归一；基准月2025-11；网格=3km供给网格；分母口径正确（覆盖率分母=配送网格总数、密度分母=城区面积/母婴客群、渗透率分母=预估…
2. **覆盖密度核算正确** — 网格覆盖率=杭州89.1%＞成都81.5%＞武汉60.3%＞西安51.7%＞沈阳40.4%（标杆95.9%）；商家密度=杭州31.3≈成都30.0＞武汉18.2＞西安13.1＞沈阳8.9商家/百km²（标杆46.0）；客群密度=杭州6.9＞…
3. **供给产能与供需比核算正确** — 月供给产能=Σ(业态商家数×业态日产能)×30：成都62.3＞杭州57.7＞武汉41.4＞西安25.3＞沈阳14.0万单（标杆132.6）；供需比=杭州0.85＞成都0.65＞武汉0.56＞西安0.40≈沈阳0.40（标杆1.04）；产能利…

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

- 本地安装：`cp -r xpert-skills/7709037494033977124 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037494033977124/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
