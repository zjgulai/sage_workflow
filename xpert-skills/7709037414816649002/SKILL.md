---
name: xpert-7709037414816649002
description: " 触发：评估舆情影响等级、舆情与危机沟通工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037414816649002"
  s2: "舆情与危机沟通工作流"
  s3: "评估舆情影响等级"
  experts: ["AGT-029", "AGT-043"]
  source: xpert-answer-pack
---
# 评估舆情影响等级

> 二级工作流「舆情与危机沟通工作流」· 三级任务「评估舆情影响等级」· tid `7709037414816649002` · 隶属专家 AGT-029, AGT-043 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **事件模型口径与币种边界正确** — 严格采用附件05四维等权25分模型（D1声量25+D2 KOL二次传播25+D3渠道GMV损失25+D4市监监管25=100分），全量使用CNY人民币口径，且按IMP-R02先完成社媒汇总与KOL节点噪声剔除
2. **社媒去噪汇总与D1得分复算准确** — 准确算得全网原始抓取500条、剔除噪声36条、有效负面声量464条（小红书186/抖音142/微博98/黑猫38），T-7基线42条→放大11.05x（D1a=8分），互动峰值小红书248,600（仅1平台破10万→D1b=6分），后18h…
3. **母婴KOL二次传播剔噪与D2复算准确** — 从24条明细中剔除4条噪声（NODE-N01已删/N02误抓/N03水军刷量/N04正面科普），基于20条有效节点准确算得：头部2/腰部6/尾部7/素人5（D2a=7分）；二次传播9条占比45.0%（贡献互动200,900/288,000=…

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

- 本地安装：`cp -r xpert-skills/7709037414816649002 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037414816649002/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
