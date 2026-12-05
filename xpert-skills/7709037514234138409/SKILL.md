---
name: xpert-7709037514234138409
description: " 触发：监控新客激活漏斗、拉新与激活工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037514234138409"
  s2: "拉新与激活工作流"
  s3: "监控新客激活漏斗"
  experts: ["AGT-035", "AGT-032"]
  source: xpert-answer-pack
---
# 监控新客激活漏斗

> 二级工作流「拉新与激活工作流」· 三级任务「监控新客激活漏斗」· tid `7709037514234138409` · 隶属专家 AGT-035, AGT-032 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **漏斗口径与数据勾稽正确** — 明确五环节定义与嵌套口径：S0注册→S1首单（注册后7天内）→S2首购激活（首单后14天内）→S3复购（首单后30天内第二单，限定已激活池）→S4会员转化（首单后90天内银卡/金卡，限定已复购池）；总注册320,000=6cohort合计（…
2. **逐级转化率与累计转化计算正确** — 首单率28.4%（91,003/320,000）、激活率67.0%（61,004/91,003）、复购率40.5%（24,703/61,004）、会员转化率58.0%（14,319/24,703）、累计注册→会员4.5%（14,319/32…
3. **Cohort逐月趋势识别正确** — 识别S3复购率由2026-01的47.5%单调降至2026-06的32.4%（累计-15.1pp），2026-05为36.7%、2026-06降至32.4%进入预警区间；S1首单率季节波动：2月24.2%春节低谷、4月32.0%大促峰值、其…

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

- 本地安装：`cp -r xpert-skills/7709037514234138409 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037514234138409/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
