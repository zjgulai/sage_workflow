---
name: xpert-7709037425339600676
description: "直播场控运营工作流是「直播电商」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖直播场次从商品链接配置、直播中实时监控（流量/转化/内容/异常）到场后复盘归档的全链路场控动作。 触发：监控直播商品转化、直播场控运营工作流、直播场控专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037425339600676"
  s2: "直播场控运营工作流"
  s3: "监控直播商品转化"
  experts: ["AGT-033", "AGT-030"]
  source: xpert-answer-pack
---
# 监控直播商品转化

> 二级工作流「直播场控运营工作流」· 三级任务「监控直播商品转化」· tid `7709037425339600676` · 隶属专家 AGT-033, AGT-030 · 状态 ready

## 技能说明

直播场控运营工作流是「直播电商」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖直播场次从商品链接配置、直播中实时监控（流量/转化/内容/异常）到场后复盘归档的全链路场控动作。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与监控范围完整** — 以DCP-01~10为唯一依据，覆盖3场次×240分钟=720行分钟台账与192条商品窗口明细；正确说明爆发期20:00-21:59、收官期22:00-23:59以及附件01/02用途分工
2. **核心指标分母口径正确** — GPM=GMV÷进入人次×1000、CTR=点击÷曝光、转化率=订单÷点击、退款率=退款金额÷GMV，百分比保留1位小数并保留分母
3. **场次分档目标判定准确** — 按S/A/B场次与爆发/收官阶段目标逐段判定：抖音96.6%黄色/100.6%达标，天猫86.6%红色/92.8%黄色，快手106.5%达标/109.0%达标；全场加权为抖音98.0%黄色、天猫88.8%红色、快手107.4%达标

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

- 本地安装：`cp -r xpert-skills/7709037425339600676 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037425339600676/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
