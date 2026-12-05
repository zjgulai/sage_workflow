---
name: xpert-7709037388957912873
description: " 触发：监控新客激活漏斗、拉新与激活工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037388957912873"
  s2: "拉新与激活工作流"
  s3: "监控新客激活漏斗"
  experts: ["AGT-035", "AGT-032"]
  source: xpert-answer-pack
---
# 监控新客激活漏斗

> 二级工作流「拉新与激活工作流」· 三级任务「监控新客激活漏斗」· tid `7709037388957912873` · 隶属专家 AGT-035, AGT-032 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **队列口径与漏斗分级定义正确** — 声明报告日2026-04-14；成熟队列2026-03-16~04-07共23天全部T+7成熟；未成熟新增2026-04-08~04-14共7天注册19,047人仅作趋势参考不入分母；6级漏斗S0注册→S1资料完善→S2加购/收藏→S3首单…
2. **注册勾稽与逐级漏斗计算正确** — 注册成功60,000人=官方商城13,200+天猫15,600+京东12,000+抖音10,800+门店私域5,400+跨境3,000；6级人数60,000→43,607→22,472→9,130→8,332→8,117；级间转化率72.6…
3. **环节归因完整且合计闭合** — 5个级间流失16,393/21,135/13,342/798/215人合计51,883人=60,000-8,117；占总流失比31.6%/40.7%/25.7%/1.5%/0.4%；S1→S2为最大漏点；每级原因分摊合计=该级流失数（如S1…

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

- 本地安装：`cp -r xpert-skills/7709037388957912873 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037388957912873/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
