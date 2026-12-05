---
name: xpert-7709037446130978601
description: " 触发：评估商家即时履约能力、本地供给运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446130978601"
  s2: "本地供给运营工作流"
  s3: "评估商家即时履约能力"
  experts: ["AGT-024", "AGT-020"]
  source: xpert-answer-pack
---
# 评估商家即时履约能力

> 二级工作流「本地供给运营工作流」· 三级任务「评估商家即时履约能力」· tid `7709037446130978601` · 隶属专家 AGT-024, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件01 FC-01~08为准：评估对象=同城即时零售12家核心履约商家（杭州/宁波/温州各4家，门店9家+前置仓3家，M-01~M-12）；评估期=2026-01-01~01-31；峰值窗口=01-18年货节大促10:00-12:00两…
2. **拣货效率轴测算正确** — 月均拣货时长按附件03 W1~W4周明细以周单量加权（非周时长简单平均）：M-01 6.4/M-02 7.8/M-03 8.9/M-04 12.6/M-05 7.1/M-06 9.4/M-07 11.8/M-08 12.8/M-09 8.2…
3. **履约准时率轴测算正确** — 月准时率=Σ周按时交付单量/月单量（附件04单量加权，非周率平均）：最高M-01 97.0%、最低M-08 87.3%；合计口径=48268/51000=94.6%；得分=100-max(0,0.98-p)×1000，M-08得0分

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

- 本地安装：`cp -r xpert-skills/7709037446130978601 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446130978601/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
