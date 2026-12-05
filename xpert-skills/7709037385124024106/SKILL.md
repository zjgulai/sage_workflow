---
name: xpert-7709037385124024106
description: "舆情与危机沟通工作流是“品牌声誉与客户关系”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“舆情事件或危机信号出现”启动，编排原子Skill并交付“完成舆情监测、危机响应与效果跟踪”。 触发：跟踪危机处置效果、舆情与危机沟通工作流、危机管理专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037385124024106"
  s2: "舆情与危机沟通工作流"
  s3: "跟踪危机处置效果"
  experts: ["AGT-029", "AGT-043"]
  source: xpert-answer-pack
---
# 跟踪危机处置效果

> 二级工作流「舆情与危机沟通工作流」· 三级任务「跟踪危机处置效果」· tid `7709037385124024106` · 隶属专家 AGT-029, AGT-043 · 状态 ready

## 技能说明

舆情与危机沟通工作流是“品牌声誉与客户关系”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“舆情事件或危机信号出现”启动，编排原子Skill并交付“完成舆情监测、危机响应与效果跟踪”。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **期间划分与边界数据清洗口径正确** — 严格按02-01~02-10(基线10天)/02-11~02-18(爆发8天)/02-19~03-04(恢复14天，含D1-D7与D8-D14)分段；从776条退货流水中剔除8笔重复撤销单并单列137单线上引导自操保留订单；门店转线上工单不…
2. **M-01声量回落（K-01）与长尾扰动识别准确** — 正确算得基线48.7→爆发311.6→恢复14天93.8条/日（回落69.9%>=60.0%），D8-D14为66.6条/日（基线1.37倍<=阈值73.1条/日），判定K-01达标；识别峰值日02-12（429条）与02-27 Reddi…
3. **M-02情感修复（K-02）与4来源结构分化计算准确** — 正面/负面占比及NSR计算分母为期间总提及声量：基线负面10.06%/NSR+47.84%→爆发50.46%/-29.48%→恢复14天15.31%（<=16.06%）/NSR+39.98%（>=+37.84%），D8-D14负面10.73…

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

- 本地安装：`cp -r xpert-skills/7709037385124024106 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037385124024106/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
