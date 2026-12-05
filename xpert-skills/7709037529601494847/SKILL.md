---
name: xpert-7709037529601494847
description: " 触发：评估新客长期价值、拉新与激活工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037529601494847"
  s2: "拉新与激活工作流"
  s3: "评估新客长期价值"
  experts: ["AGT-035", "AGT-032"]
  source: xpert-answer-pack
---
# 评估新客长期价值

> 二级工作流「拉新与激活工作流」· 三级任务「评估新客长期价值」· tid `7709037529601494847` · 隶属专家 AGT-035, AGT-032 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **人群分群可执行字段完整** — 覆盖4个人群（G1孕早期孕0-12周/G2孕中晚期孕13-40周/G3 0-6月新生儿/G4 6-24月幼儿），每群含年龄段、孕期或月龄阶段、消费力档、渠道来源、行为特征五类可执行字段，并给出判定顺序（先孕周后月龄）、迁移边界（孕13周/月…
2. **分渠道CAC测算口径正确** — 给出单格CAC=渠道×人群花费÷新客数、渠道混合CAC与全盘混合CAC三个层级；渠道混合CAC：门店63.58/私域74.80/天猫123.64/小红书204.49/抖音218.32/跨境244.90（元/人），全盘混合CAC=¥5,910…
3. **LTV计算推导链完整** — LTV(w)=贡献毛利率30%×(首单AOV+窗口内期望复购单数×复购客单价)；首单AOV=人群基础客单价×渠道系数（0.85/1.00/1.15/1.05/0.95/1.60）；时间窗T+30/90/180/365映射第1/3/6/12月…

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

- 本地安装：`cp -r xpert-skills/7709037529601494847 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037529601494847/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
