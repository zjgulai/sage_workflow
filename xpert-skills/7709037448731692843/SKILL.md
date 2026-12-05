---
name: xpert-7709037448731692843
description: " 触发：监控品牌舆情信号、舆情与危机沟通工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037448731692843"
  s2: "舆情与危机沟通工作流"
  s3: "监控品牌舆情信号"
  experts: ["AGT-029", "AGT-043"]
  source: xpert-answer-pack
---
# 监控品牌舆情信号

> 二级工作流「舆情与危机沟通工作流」· 三级任务「监控品牌舆情信号」· tid `7709037448731692843` · 隶属专家 AGT-029, AGT-043 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **MON-01监控时空窗口与固定汇率锚口径正确** — 严格采用2026-08-18~09-16(30天)基线窗、2026-09-17~09-30(14天)观测窗（前7天09-17~09-23/近7天09-24~09-30）；采用USD为主口径，固定汇率锚USD/CNY=7.10、EUR/CNY…
2. **多语种信号清洗与噪声剔除对账准确** — 从附件02共68条英/德/西原始采集中准确剔除10条噪声（剔除-Bot水军4条、剔除-词义歧义3条、剔除-同源重复2条、剔除-内部测试1条），保留58条有效信号归入CLU-01~08，且分平台14天有效捕获数合计与附件01近14天风险词捕获…
3. **8平台宏观声量基线与突变检测复算准确** — 基于352行日度流水复算8平台30天μ/σ/基线负面率及近7天日均/Z-Score/WoW/ΔNeg，正确识别5个宏观异常平台（Mercado Libre MX Z=3.42/WoW+66.7%、TikTok US Z=3.01、Reddi…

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

- 本地安装：`cp -r xpert-skills/7709037448731692843 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037448731692843/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
