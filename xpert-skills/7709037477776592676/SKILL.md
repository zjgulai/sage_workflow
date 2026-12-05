---
name: xpert-7709037477776592676
description: " 触发：划分广告目标人群、效果广告投放工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037477776592676"
  s2: "效果广告投放工作流"
  s3: "划分广告目标人群"
  experts: ["AGT-032"]
  source: xpert-answer-pack
---
# 划分广告目标人群

> 二级工作流「效果广告投放工作流」· 三级任务「划分广告目标人群」· tid `7709037477776592676` · 隶属专家 AGT-032 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **规则口径与优先级引用准确** — 准确遵循SEG-01~12：锚点2026-05-20；四象限为核心/兴趣/竞品/排除；排除优先于一切正向归属，排除原因E02>E01>E03；正向顺序C01>C02>C03>X01>I01>I03>X02>I02>O01；超期0天新鲜、1~…
2. **RFM评分与分层计算准确** — 按R/F/M分箱和(0.40R+0.35F+0.25M)×20复算11个聚合层，分布为RFM-S 7,800人/9.29%、RFM-A 12,200人/14.52%、RFM-B 14,300人/17.02%、RFM-C 29,300人/34…
3. **LTV预测与LTV分层计算准确** — 按预测12月LTV毛利=年均消费×毛利率×留存系数复算，LTV-S/A/B/C分别为7,800/18,300/25,400/32,500人，占9.29%/21.79%/30.24%/38.69%；预测毛利总额32,458,096元，人均38…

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

- 本地安装：`cp -r xpert-skills/7709037477776592676 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037477776592676/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
